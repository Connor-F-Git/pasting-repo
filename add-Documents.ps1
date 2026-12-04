# Uploads local files to a screening using the DEV Power App's document-upload flow.
#
# Example:
# .\Add-Documents-to-Screening.ps1 -EnvironmentUrl 'https://YOUR_ENVIRONMENT.crm9.dynamics.com' `
#     -TenantId 'YOUR_TENANT_ID' -ClientId 'YOUR_CLIENT_ID' `
#     -ScreeningId '00000000-0000-0000-0000-000000000000' `
#     -District 'Philadelphia' -FolderPath C:\Documents\Files
#
# Use -FilePath .\0001.txt, .\0002.txt for individual files, or a wildcard.
# FolderPath uploads files directly in that folder.
#
# The upload flow rejects Dynamics tokens, so after the same device-code login used by
# Run-JMeter-Tests.ps1 the script exchanges the refresh token for a token for the
# upload gateway. It tries each -UploadResource until the gateway accepts one.

[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Files')]
param(
    [Parameter(Mandatory)]
    [string]$EnvironmentUrl,

    [Parameter(Mandatory)]
    [string]$TenantId,

    [Parameter(Mandatory)]
    [string]$ClientId,

    [Parameter(Mandatory)]
    [guid]$ScreeningId,

    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string]$District,

    [Parameter(Mandatory, ParameterSetName = 'Files')]
    [ValidateNotNullOrEmpty()]
    [string[]]$FilePath,

    [Parameter(Mandatory, ParameterSetName = 'Folder')]
    [ValidateNotNullOrEmpty()]
    [string]$FolderPath,

    # PowerApps Service, Azure API Hub (first-party app IDs, then their URL identifiers).
    [string[]]$UploadResource = @(
        '475226c6-020e-4fb2-8a90-7a972cbfc1d4',
        'fe053c5f-3692-4f14-aef2-ee34fc081cae',
        'https://service.powerapps.com',
        'https://apihub.azure.com'
    )
)

$ErrorActionPreference = 'Stop'

if (-not ([System.Uri]::IsWellFormedUriString($EnvironmentUrl, [System.UriKind]::Absolute)) -or
    ([System.Uri]$EnvironmentUrl).Scheme -ne 'https') {
    throw "EnvironmentUrl '$EnvironmentUrl' must be a valid HTTPS URL."
}
if ($ScreeningId -eq [guid]::Empty) {
    throw 'ScreeningId must not be empty.'
}
if ([string]::IsNullOrWhiteSpace($District)) {
    throw 'District must not be blank.'
}

$files = @(
    if ($PSCmdlet.ParameterSetName -eq 'Folder') {
        $folder = Get-Item -LiteralPath $FolderPath -ErrorAction Stop
        if (-not $folder.PSIsContainer) {
            throw "'$FolderPath' is not a folder."
        }
        Get-ChildItem -LiteralPath $folder.FullName -File -ErrorAction Stop
    }
    else {
        foreach ($path in $FilePath) {
            $items = @(Get-Item -Path $path -ErrorAction Stop)
            if ($items.Count -eq 0) {
                throw "No files match '$path'."
            }
            foreach ($item in $items) {
                if ($item.PSIsContainer) {
                    throw "'$($item.FullName)' is not a file; use -FolderPath to upload a folder."
                }
                $item
            }
        }
    }
)
if ($files.Count -eq 0) {
    throw 'No files to upload.'
}
$duplicates = @($files | Group-Object Name | Where-Object Count -gt 1)
if ($duplicates.Count -gt 0) {
    throw "File names must be unique: $(($duplicates.Name) -join ', ')."
}

$approvedFiles = @(
    foreach ($file in $files) {
        if ($PSCmdlet.ShouldProcess("$ScreeningId / $($file.Name)", 'Upload document')) {
            $file
        }
    }
)
if ($approvedFiles.Count -eq 0) {
    return
}

$scope = $EnvironmentUrl.TrimEnd('/') + '/.default'
$deviceResponse = Invoke-RestMethod `
    -Method POST `
    -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/devicecode" `
    -Body @{ client_id = $ClientId; scope = "$scope offline_access" } `
    -ContentType 'application/x-www-form-urlencoded'

Write-Host $deviceResponse.message
Write-Host ''

$tokenBody = @{
    grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
    client_id   = $ClientId
    device_code = $deviceResponse.device_code
}

$accessToken = $null
$refreshToken = $null
$interval = [int]$deviceResponse.interval
while ($null -eq $accessToken) {
    Start-Sleep -Seconds $interval
    try {
        $tokenResponse = Invoke-RestMethod `
            -Method POST `
            -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
            -Body $tokenBody `
            -ContentType 'application/x-www-form-urlencoded' `
            -ErrorAction Stop
        $accessToken = $tokenResponse.access_token
        $refreshToken = $tokenResponse.refresh_token
    }
    catch {
        $err = ($_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue).error
        if ($err -eq 'authorization_pending') { continue }
        elseif ($err -eq 'slow_down') { $interval += 5; continue }
        elseif ($err -eq 'authorization_declined') { throw 'Login was declined.' }
        elseif ($err -eq 'expired_token') { throw 'Device code expired.' }
        else { throw }
    }
}

Write-Host 'Authenticated successfully.'

if ([string]::IsNullOrWhiteSpace($refreshToken)) {
    throw 'Login did not return a refresh token, so a token for the upload gateway cannot be requested.'
}

function Get-UploadToken {
    param([Parameter(Mandatory)][string]$Resource)

    return Invoke-RestMethod `
        -Method POST `
        -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
        -Body @{
        grant_type    = 'refresh_token'
        client_id     = $ClientId
        refresh_token = $refreshToken
        scope         = ($Resource.TrimEnd('/') + '/.default offline_access')
    } `
        -ContentType 'application/x-www-form-urlencoded' `
        -ErrorAction Stop
}

function Get-ErrorText {
    param([Parameter(Mandatory)]$ErrorRecord)

    $text = $ErrorRecord.Exception.Message
    if (-not [string]::IsNullOrWhiteSpace($ErrorRecord.ErrorDetails.Message)) {
        $text += "`nServer response: $($ErrorRecord.ErrorDetails.Message)"
    }
    return $text
}

$requestUri = 'https://power-apis-usgov001-public.azure-apihub.us/invoke'
$headers = @{
    'origin'                     = 'https://apps.gov.powerapps.us'
    'x-ms-client-app-id'         = '/providers/Microsoft.PowerApps/apps/c47bba89-620f-4843-a366-67d61f496077'
    'x-ms-client-environment-id' = '/providers/Microsoft.PowerApps/environments/cd41fbce-ad08-eda4-a992-1fe9de5a00f5'
    'x-ms-client-tenant-id'      = 'b397c653-5b19-463f-b9fc-af658ded9128'
    'x-ms-client-session-id'     = [guid]::NewGuid().ToString()
    'x-ms-licensecategorization' = 'PREMIUM40K'
    'x-ms-licensecontext'        = 'POWERAPPS'
    'x-ms-request-method'        = 'POST'
    'x-ms-request-url'           = '/apim/logicflows/c9c926dde411767c065523d85bcded3e-16a8771901c492b0/triggers/manual/run?api-version=2015-02-01-preview'
    'x-ms-user-agent'            = 'PowerApps/3.26112.11 (Web Player; AppName=c47bba89-620f-4843-a366-67d61f496077)'
}

# The resource whose token the gateway accepts is found on the first upload, then reused.
$workingResource = $null
$resourceFailures = [System.Collections.Generic.List[string]]::new()
$tokenExpiry = [datetime]::MinValue
$uploadToken = $null

foreach ($file in $approvedFiles) {
    $content = [Convert]::ToBase64String([IO.File]::ReadAllBytes($file.FullName))
    $body = @{
        text   = $ScreeningId.ToString()
        text_1 = $District
        file   = @{
            name         = $file.Name
            contentBytes = $content
        }
    } | ConvertTo-Json -Depth 4 -Compress
    $bodyBytes = [Text.Encoding]::UTF8.GetBytes($body)

    $candidates = if ($workingResource) { @($workingResource) } else { @($UploadResource) }
    $uploaded = $false

    foreach ($resource in $candidates) {
        if ($resource -ne $workingResource -or [datetime]::UtcNow -ge $tokenExpiry) {
            try {
                $uploadTokenResponse = Get-UploadToken -Resource $resource
            }
            catch {
                $resourceFailures.Add("${resource}: token request failed: $(Get-ErrorText $_)")
                continue
            }
            $uploadToken = $uploadTokenResponse.access_token
            if ($uploadTokenResponse.refresh_token) { $refreshToken = $uploadTokenResponse.refresh_token }
            $tokenExpiry = [datetime]::UtcNow.AddSeconds([int]$uploadTokenResponse.expires_in - 120)
        }

        $headers['Authorization'] = "Bearer $uploadToken"
        $headers['x-ms-client-request-id'] = [guid]::NewGuid().ToString()
        try {
            Invoke-RestMethod -Method Post -Uri $requestUri -Headers $headers `
                -ContentType 'application/json' -Body $bodyBytes `
                -ErrorAction Stop | Out-Null
            $workingResource = $resource
            $uploaded = $true
            break
        }
        catch {
            $errorText = Get-ErrorText $_
            if (-not $workingResource -and $errorText -match 'Token validation failed|Bad authorization token') {
                $resourceFailures.Add("${resource}: rejected by upload gateway: $errorText")
                continue
            }
            throw "Upload request failed for '$($file.FullName)': $errorText"
        }
    }

    if (-not $uploaded) {
        throw "Could not get a token the upload gateway accepts. Tried:`n$($resourceFailures -join "`n")"
    }
    Write-Host "Upload request completed: $($file.Name)"
}
