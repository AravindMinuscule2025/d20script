Import-Module PnP.PowerShell


$itemStartTime = Get-Date

Write-Host ">>> Started processing '$Title' at $itemStartTime" -ForegroundColor Gray
# Access token Variables
$siteId = ""
$tenantId = ""
$clientId = ""
$clientSecret = ""

$global:expiryTime = $null
#Access token function 
function Get-AccessToken {
  $tokenUrl = "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token"

  $body = @{
    grant_type    = "client_credentials"
    scope         = "https://graph.microsoft.com/.default"
    client_id     = $clientId
    client_secret = $clientSecret
  }

  $tokenResponse = Invoke-RestMethod -Method Post -Uri $tokenUrl -Body $body
  $token = $tokenResponse.access_token
  $expiresIn = $tokenResponse.expires_in   #  3599 (1 hour)
  $global:expiryTime = (Get-Date).AddSeconds($expiresIn)
  Write-Host "Access token acquired. Expires at $global:expiryTime" -ForegroundColor Green
  return $token
}
#token generation
$token = Get-AccessToken
# Array to collect error messages
$errorMessages = @()
# Function to send error email
function Send-ErrorMail {
  param(
    [string]$fromUser,
    [string]$toUser,
    [string]$subject,
    [array]$messages,
    [string]$token
  )

  $htmlBody = @"
<html>
   <body>
   Hi Team,<br><br>
    Please find below the errors identified during the file move process
    <h2 style='color:red;'> Errors Summary:</h2>
        <ol>
"@
  # Group messages by Category so category is printed once
  $grouped = $messages | Group-Object Category

  foreach ($g in $grouped) {
    $htmlBody += "<h3 style='color:blue;'>$($g.Name) ($($g.Count))</h3><ol>"

    foreach ($msg in $g.Group) {
      # Replace newlines in the Message property only
      $msgHtml = $msg.Message -replace "`n", "<br>"
      $htmlBody += "<li>$msgHtml</li>"
    }

    $htmlBody += "</ol><br>"
  }

  # End HTML
  $htmlBody += @"
    <p>Please review and take necessary action.</p>
  </body>
</html>
"@

  $mail = @{
    message         = @{
      subject      = $subject
      body         = @{
        contentType = "HTML"
        content     = $htmlBody
      }
      toRecipients = @(
        @{ emailAddress = @{ address = $toUser } }
      )
    }
    saveToSentItems = "true"
  } | ConvertTo-Json -Depth 5

  $uri = "https://graph.microsoft.com/v1.0/users/$fromUser/sendMail"

  try {
    Invoke-WebRequest -Method Post -Uri $uri `
      -Headers @{ Authorization = "Bearer $token"; "Content-Type" = "application/json" } `
      -Body $mail | Out-Null
    Write-Host "Email sent successfully: $subject" -ForegroundColor Green
  }
  catch {
    Write-Error "Failed to send email: $($_.Exception.Message)"
  }
}

# 1. Get items from source list
$listName = "D2OMetadata"
$listItemsApi = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listName/items?expand=fields&top=5000"
$listItemsAll = Invoke-RestMethod -Uri $listItemsApi -Headers @{ Authorization = "Bearer $token" }
$listItems = $listItemsAll.value

Write-Host $listItems.Count

# 2. Get files from source library
$libraryDriveId = "b!BzAxdNAlSUOpTE-0cKY5cx_xrr1o_f1FhUdZHct2g2vxRFCsmVGOTpv9Vr8a9HZq"
$filesApi = "https://graph.microsoft.com/v1.0/drives/$libraryDriveId/root/children?top=5000"
$files = Invoke-RestMethod -Uri $filesApi -Headers @{ Authorization = "Bearer $token" }

$targetFileNames = @{}
foreach ($file in $files.value) {
  $fileName = $file.Name
  $fileId = $file.id      
  $fileSize = $file.size      # File size in bytes
  $targetFileNames[$fileName] = [PSCustomObject]@{
    Id   = $fileId
    Size = $fileSize
  }
}
# 3. Get overall site collection folder and site url list 
$folderRefList = "foldercode&siteurl"
$folderRefItemsApi = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$folderRefList/items?expand=fields&top=5000"
$folderRefItems = Invoke-RestMethod -Uri $folderRefItemsApi -Headers @{ Authorization = "Bearer $token" }

# Hashtable for foldercode -> siteurl
$folderCodeToUrl = @{}
foreach ($ref in $folderRefItems.value) {
  $code = $ref.fields.field_3
  $url = $ref.fields.field_2
  $folderCodeToUrl[$code] = $url
   
}
# 4. Get all site document libraries and their IDs
$allSiteItems = @()
$AllSiteDetailsList = "SiteList&Library-ID'S"
$siteListItemsApi = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$AllSiteDetailsList/items?expand=fields&top=1000"
$siteListItemsAll = Invoke-RestMethod -Uri $siteListItemsApi -Headers @{ Authorization = "Bearer $token" }
foreach ($item in $siteListItemsAll.value) {
  $obj = [PSCustomObject]@{
    Title   = $item.fields.Title
    ListID  = $item.fields.field_2
    siteID  = $item.fields.field_4
    SiteURL = $item.fields.field_5
         
  }

  $allSiteItems += $obj
}

# 5. Get all site document libraries and their IDs
$allTermstoreItems = @()
$AllTermstoreValuesList = "TermStoreDocumetTypeList"
$siteListItemsApi = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$AllTermstoreValuesList/items?expand=fields&top=1000"
$siteListItemsAll = Invoke-RestMethod -Uri $siteListItemsApi -Headers @{ Authorization = "Bearer $token" }
foreach ($item in $siteListItemsAll.value) {
  $obj = [PSCustomObject]@{
    DocumentCategory = $item.fields.field_1
    DocumentType     = $item.fields.field_2
    DocumentTypeGuid = $item.fields.field_3
           
  }

  $allTermstoreItems += $obj
}

$itemsWithSite = @()
foreach ($item in $listItems) {
  $fields = $item.fields
  $title = $fields.Title
  $PropertyCode = $fields.PropertyCode
  $DocumentCategory = $fields.DocumentCategory
  $DocumentType = $fields.DocumentType
  # --- Validate DocumentType against TermStore ---
  $matchedTerm = $allTermstoreItems | Where-Object {
    $_.DocumentCategory -eq $DocumentCategory -and
    $_.DocumentType -eq $DocumentType
  }
  if (-not $matchedTerm) {
    $errorMessages += [PSCustomObject]@{
      Category = "Metadata Error"
      Message  = "<b>DocumentType not found in TermStore list</b>`nFileName: $title`nDocumentCategory: $DocumentCategory`nDocumentType: $DocumentType"
    }
    continue
  }
  $taxonomyValue = "$($matchedTerm.DocumentType)|$($matchedTerm.DocumentTypeGuid)"
  # --- Validate FolderCode ---
  if (-not $folderCodeToUrl.ContainsKey($PropertyCode)) {
    $errorMessages += [PSCustomObject]@{
      Category = "Validation Error"
      Message  = "<b>FolderCode not found in reference list</b>`n  FileName: $title`n FolderCode: $PropertyCode"
    }

    continue
  }
  # --- Validate Title exists in target file names ---
  if (-not $targetFileNames.ContainsKey($title)) {
    $errorMessages += [PSCustomObject]@{
      Category = "Validation Error"
      Message  = "<b>File not found in targetFileNames list</b>`n  FileName: $title`n "
    }
        
    continue
  }
  # If all validations pass, process the item
  $itemsWithSite += [PSCustomObject]@{
    Title            = $title
    PropertyCode     = $PropertyCode
    DocumentCategory = $DocumentCategory  
    DocumentType     = $DocumentType
    TaxonomyValue    = $taxonomyValue
    SiteUrl          = $folderCodeToUrl[$PropertyCode]

  }
}

$MainSiteUrl = "https://minusculerootoutlook.sharepoint.com/sites/Europe"
Connect-PnPOnline -Url $MainSiteUrl -ClientId $clientId -Interactive
$mainsitectx = Get-PnPContext

write-host "Processing count: $($itemsWithSite.Count)"

foreach ($item in $itemsWithSite) {

  $fileSucceeded  = $true
  #token generation
  $now = Get-Date
  if ($now -ge $global:expiryTime.AddMinutes(-5)) {
    $token = Get-AccessToken
  }
  else {
    Write-Host "Using valid token. Expires at $global:expiryTime" -ForegroundColor Yellow
  }
  $Title = $item.Title
  $Propertycode = $item.PropertyCode
  $DocumentCategory = $item.DocumentCategory
  $DocumentType = $item.DocumentType
  $siteUrl = $item.SiteUrl
  $taxonomyValue = $item.TaxonomyValue
       

  $matchSourceDrive = $allSiteItems | Where-Object { $_.Title -eq "D2ODocuments" }
  if ($null -eq $matchSourceDrive) {
    Write-Host "Source drive 'Europe_source_files' not found. Skipping site $siteUrl" -ForegroundColor Red
    continue
  }
  $sourceDriveId = $matchSourceDrive.ListID
  # Get target drive ID for "Documents" library in this site
  $matchTargetDrive = $allSiteItems | Where-Object { $_.SiteURL -eq $siteUrl -and $_.Title -eq "Documents" }
 
  if ($null -eq $matchTargetDrive) {
    Write-Host "Target drive 'Documents' not found for site $siteUrl. Skipping." -ForegroundColor Red
    continue
  }

  $targetDriveId = $matchTargetDrive.ListID
  try {    
    $foldername = "property-$Propertycode"
              
    $fileInfo = $targetFileNames[$Title]
    if (-not $fileInfo) {
      Write-Host "No file info found for '$Title' — skipping." -ForegroundColor DarkYellow
      continue
    }
    $sourceItemId = $fileInfo.Id
    $fileSize = $fileInfo.Size   
           
    # Declare globally before if/else
    $response = $null
    $fileId = $null           
                      
    #less then 50 mb put
    if ($fileSize -le 50MB) {
      $downloadUrl = "https://graph.microsoft.com/v1.0/drives/$sourceDriveId/items/$sourceItemId/content"
      $fileBytes = Invoke-WebRequest -Uri $downloadUrl -Headers @{ Authorization = "Bearer $token" } -Method GET

      # === 4. Upload to target folder ===
      $uploadUrl = "https://graph.microsoft.com/v1.0/drives/$targetDriveId/root:/$foldername/${Title}:/content"
      $maxUploadTries = 5
 
      for ($uploadAttempt = 1; $uploadAttempt -le $maxUploadTries; $uploadAttempt++) {
        try {
          Write-Host "Attempt $uploadAttempt : Uploading '$Title' ($fileSize MB)..." -ForegroundColor Yellow

          $response = Invoke-WebRequest -Uri $uploadUrl `
            -Headers @{ Authorization = "Bearer $token"; "Content-Type" = "application/octet-stream" } `
            -Method PUT -Body $fileBytes.Content
          if ($response.StatusCode -eq 201 -or $response.StatusCode -eq 200) {
            Write-Host "Upload successful (StatusCode: $($response.StatusCode))" -ForegroundColor Green
            $responseJson = $response.Content | ConvertFrom-Json
            $fileId = $responseJson.id
            write-Host " Uploaded file ID: $fileId" -ForegroundColor Gray
            break  #  exit loop once successful
          }
                           
        }
        catch {
          $errordetails = $_.Exception.Message 
          Write-Host "Upload failed on attempt $uploadAttempt → $_" -ForegroundColor Red
          if ($uploadAttempt -lt $maxUploadTries) {
            Write-Host "Retrying in 1 seconds..." -ForegroundColor DarkYellow
            Start-Sleep -Seconds 1
          }
          else {
            throw  $errordetails 
          }
        }
      }
    }
    else {          
      Write-Host "Copying large file ($fileSize bytes) → using Graph copy API"
      $moveApi = "https://graph.microsoft.com/v1.0/drives/$sourceDriveId/items/$sourceItemId/copy?@microsoft.graph.conflictBehavior=replace"
      $body = @{
        parentReference = @{
          driveId = $targetDriveId
          path    = $foldername
        }
        name            = $Title

      } | ConvertTo-Json -Depth 3
                 
      $headers = @{
        "Authorization" = "Bearer $token"
        "Content-Type"  = "application/json"
        "Prefer"        = "respond-async"
      }
      $maxCopyTries = 5
      for ($copyAttempt = 1; $copyAttempt -le $maxCopyTries; $copyAttempt++) {
        try {
          Write-Host "Attempt $copyAttempt : Sending Copy API request..." -ForegroundColor Yellow

          $response = Invoke-WebRequest -Uri $moveApi -Method POST -Headers $headers -Body $body
          if ($response.StatusCode -eq 202 -or $response.StatusCode -eq 200) {
            Write-Host "Copy request accepted by Graph (StatusCode: $($response.StatusCode))" -ForegroundColor Green
            break  # Exit loop once successful
          }
                        
        }
        catch {
          $errordetails = $_.Exception.Message
          Write-Host "Copy API request failed on attempt $copyAttempt → $_" -ForegroundColor Red
          if ($copyAttempt -lt $maxCopyTries) {
            Write-Host "Retrying in 5 seconds..." -ForegroundColor DarkYellow
            Start-Sleep -Seconds 5
          }
          else {
            throw $errordetails
          }
        }
                            
      }
      # Large file, async copy → poll until completed
      $locationUrl = $response.Headers.Location[0]
      $completed = $false
      $maxTries = 5
      $attempt = 0
      for ($attempt = 1; $attempt -le $maxTries; $attempt++) {
        $sizeMB = [math]::Round($fileSize / 1MB, 2)

        $pollInterval = [math]::Ceiling(($sizeMB / 50) * 5 * 4) # Poll interval in seconds
                    
        $startTime = Get-Date  # Track attempt start
        while (-not $completed) {
          $now = Get-Date
          $elapsed = ($now - $startTime).TotalSeconds
                        
          # Exit this attempt if it exceeds pollInterval threshold
          if ($elapsed -ge $pollInterval) {
            Write-Host "Exceeded $pollInterval sec in attempt $attempt, moving to next..." -ForegroundColor DarkYellow
            break
          }
                        
          try {
            Start-Sleep -Seconds 5
            Write-Host "Sleeping $pollInterval sec before next poll (FileSize: $sizeMB MB)" -ForegroundColor Gray
            $fileStatus = Invoke-WebRequest -Uri $locationUrl
            $statusJson = $fileStatus.Content | ConvertFrom-Json
            Write-Host "Copy progress for '$Title': $($statusJson.percentComplete)%" -ForegroundColor Cyan
            if ($statusJson.status -eq "completed") {
              Write-Host " Copy Task completed for '$Title'" -ForegroundColor Green
              $completed = $true
            }
            elseif ($statusJson.status -eq "failed") {
              throw " Copy failed for $Title → $($statusJson.error.message)"
            }
          }
          catch {
            $errordetails = $_.Exception.Message
            break  # Exit while loop to retry
          }
        }
                
      }
      if (-not $completed) {
        throw " Copy did not complete after $maxTries attempts for '$Title' → $errordetails"
      }
                 
    }
    
    $fullSiteUrl = "https://minusculerootoutlook.sharepoint.com$siteUrl"
    Connect-PnPOnline -Url $fullSiteUrl -ClientId $clientId -Interactive
    $ctx = Get-PnPContext
    $maxRetries = 5

    for ($attempt = 1; $attempt -le $maxRetries ; $attempt++) {
      try {
      Write-Host "MetadataAttempt $attempt : Uploading '$Title' ($fileSize MB)..." -ForegroundColor Yellow

        $TargetFileURL = "$siteUrl/Documents/$foldername/$Title"
        $fileObj = $ctx.Web.GetFileByServerRelativeUrl($TargetFileURL)
       
        #  Load LIST ITEM
        $listItem  = $fileObj.ListItemAllFields
        $ctx.Load($listItem)
        #  Set metadata (queue only)
        $listItem["DocumentCategory"] = $DocumentCategory
        $listItem["DocumentType"] = $taxonomyValue

        $listItem.Update()
        $ctx.ExecuteQuery()

        Write-Host "metadata processing Done"
        break
      }
      catch {
        $errordetails = $_.Exception.Message 
        if ($attempt -lt $maxRetries) {
          Start-Sleep -Seconds 1  
        }
          
        else {
          throw $errordetails
        }
      }

    }
  }
  catch {
              
    $errorMessage = $_.Exception.Message

    $errorMessages += [PSCustomObject]@{
      Category = "Processing Error"
      Message  = "<b>Processing Error</b>`n  FileName: $title`n FolderCode: $foldername `n  ErrorMessage: <span style='color:red'>$errorMessage</span>"
    }
    $fileSucceeded  = $false
    continue
  }

  if ($fileSucceeded) {
    $maxLogTries = 5
    for ($logAttempt = 1; $logAttempt -le $maxLogTries  ; $logAttempt++) {
      try {
         Write-Host "logAttempt $logAttempt : Uploading '$Title' ($fileSize MB)..." -ForegroundColor Yellow
        $logList = $mainsitectx.Web.Lists.GetByTitle("D2OProcessedLogList")
        $logItemInfo = New-Object Microsoft.SharePoint.Client.ListItemCreationInformation
        $logItem = $logList.AddItem($logItemInfo)
        $logItem["Title"] = $Title
        $logItem["PropertyCode"] = $PropertyCode
        $logItem["DocumentCategory"] = $DocumentCategory
        $logItem["DocumentType"] = $DocumentType

        $logItem.Update()
        $mainsitectx.ExecuteQuery()
         Write-Host "log added"

        break
      }
      catch {
        $errordetails = $_.Exception.Message
        $errorMessages += [PSCustomObject]@{
          Category = "Processing Error"
          Message  = "<b>Processing Error</b>`n  FileName: $title`n FolderCode: $folderName `n    ErrorMessage: <span style='color:red'>$errordetails</span>"
        }
        if ($logAttempt -lt $maxLogTries) {
          Write-Host "Retrying in 5 seconds..." -ForegroundColor DarkYellow
          Start-Sleep -Seconds 5
        }
        else {
          throw "Logging failed after $maxLogTries attempts. Error: $errordetails"
        }
      }
    }

  }
  else {
    Write-Host " Skipping log for $fileName because not all folder updates succeeded" -ForegroundColor Yellow
  }

}
if ($errorMessages.Count -gt 0) {
  $now = Get-Date
  if ($now -ge $global:expiryTime.AddMinutes(-5)) {
    $token = Get-AccessToken
  }
  else {
    Write-Host "Using valid token. Expires at $expiryTime" -ForegroundColor Yellow
  }
  Send-ErrorMail -fromUser "" `
    -toUser "" `
    -subject "D20 File processing Script (Copy API & CSOM) -  Errors ($($errorMessages.Count) issues)" `
    -messages $errorMessages `
    -token $token
}

$itemEndTime = Get-Date
$itemDuration = New-TimeSpan -Start $itemStartTime -End $itemEndTime
Write-Host "<<< Finished processing '$Title' at $itemEndTime (Duration: $($itemDuration.TotalSeconds) seconds)" -ForegroundColor Yellow