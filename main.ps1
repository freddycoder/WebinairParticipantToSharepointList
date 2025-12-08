
param(
    [string]$TenantId = "",
    [string]$ClientId = "",
    [string]$ClientSecret = "",
    [string]$WebinarId = "",
    [string]$SiteName = "",
    [string]$ListName = "",
    [string]$SharepointDomain = ""
)

# Initialize variables for later use
$SiteId      = ""
$ListId      = ""

# Exit on error
$ErrorActionPreference = "Stop"

$body = @{
    client_id     = $ClientId
    scope         = "https://graph.microsoft.com/.default"
    client_secret = $ClientSecret
    grant_type    = "client_credentials"
}

$tokenResponse = Invoke-RestMethod `
    -Method POST `
    -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
    -Body $body `
    -ContentType "application/x-www-form-urlencoded"

$AccessToken = $tokenResponse.access_token

Write-Host "Access Token acquired. $AccessToken"

$headers = @{
    Authorization = "Bearer $AccessToken"
}

# Get the webinars
$uri = "https://graph.microsoft.com/v1.0/solutions/virtualEvents/webinars/$WebinarId"
$webinar = Invoke-RestMethod -Method GET -Uri $uri -Headers $headers
$webinar | Select-Object `
    id, `
    subject, `
    description, `
    startDateTime, `
    endDateTime, `
    registrationType, `
    isRegistrationRequired, `
    totalRegistrantsCount, `
    totalAttendeesCount

# List webinar registrants
$uri = "https://graph.microsoft.com/v1.0/solutions/virtualEvents/webinars/$WebinarId/registrations"

Write-Host "Http: GET $uri"
$registrants = Invoke-RestMethod -Method GET -Uri $uri -Headers $headers

$registrants.value | Select-Object `
    firstName, `
    lastName, `
    email, `
    registrationDateTime, `
    status

Write-Host "Total Registrants: $($registrants.value.Count)"

# Publish the participants to a SharePoint list

# Récupérer le site
$site = Invoke-RestMethod `
  -Uri "https://graph.microsoft.com/v1.0/sites/$($SharepointDomain):/sites/$SiteName" `
  -Headers $Headers `
  -Method GET

Write-Host "Sites listed:"
$site | ConvertTo-Json -Depth 5
$SiteId = $site.id

# Récupérer les listes

$lists = Invoke-RestMethod `
  -Uri "https://graph.microsoft.com/v1.0/sites/$SiteId/lists" `
  -Headers $Headers `
  -Method GET

Write-Host "Lists listed:"
$lists.value | Select-Object id, displayName

$List = $lists.value | Where-Object { $_.displayName -eq $ListName }
$ListId = $List.id

Write-Host "Using List Id: $ListId"

# Obtenir le contenu de la liste des participants
$listContents = Invoke-RestMethod `
    -Uri "https://graph.microsoft.com/v1.0/sites/$SiteId/lists/$ListId/items?expand=fields" `
    -Headers $Headers `
    -Method GET

Write-Host "List contents retrieved. Total items: $($listContents.value.Count)"
$listContents.value | ConvertTo-Json -Depth 5

$headers = @{
    Authorization = "Bearer $AccessToken"
    'Content-Type' = "application/json"
}

# Creer la liste des participants
foreach ($registrant in $registrants.value) {
    # Si l'élément existe déjà, on ne le crée pas
    $existingItem = $listContents.value | Where-Object {
        $_.fields.Email -eq $registrant.email
    }

    if ($existingItem) {
        Write-Host "Item for $($registrant.email) already exists. Skipping."
        continue
    }

    $ItemBody = @{
        fields = @{
            Title       = "$($registrant.firstName) $($registrant.lastName)"
            Email       = $registrant.email
            RegistrationDateTime = $registrant.registrationDateTime
            Status      = $registrant.status
        }
    } | ConvertTo-Json -Depth 5

    Write-Host "Creating item for $($registrant.email)"

    $Url = "https://graph.microsoft.com/v1.0/sites/$SiteId/lists/$ListId/items"

    $response = Invoke-RestMethod `
        -Uri $Url `
        -Method POST `
        -Headers $Headers `
        -Body $ItemBody

    Write-Host "Item created with ID: $($response.id)"
}
