# Uploads local files to a screening the same way the Power App does: a POST to the app's
# upload flow through the Power Apps API hub (the request recorded in upload_File.har).
#
# Automatic sign-in (same device-code login as Run-JMeter-Tests.ps1):
# .\Add-Documents-to-Screening.ps1 -EnvironmentUrl "https://p365fedscreenqa.crm9.dynamics.com" `
#     -TenantId "YOUR_TENANT_ID" -ClientId "YOUR_CLIENT_ID" `
#     -ScreeningId "00000000-0000-0000-0000-000000000000" `
#     -District "Philadelphia" -FolderPath "C:\Documents\Files"
#
# After the login the script requests a token for the upload service and tries each
# -UploadResource until the upload endpoint accepts one. If none is accepted it lists the
# reason for each. As a fallback, pass the token the app itself uses with -BearerToken:
# in the Power App press F12 > Network, click any request named "invoke", and copy the
# value of its "authorization" request header (valid for about an hour).
#
# Use -FilePath .\0001.txt, .\0002.txt (wildcards allowed) instead of -FolderPath for specific files.

[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Files')]
param(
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

    [string]$BearerToken,

    # Same inputs as Run-JMeter-Tests.ps1. When given (and -BearerToken is not), the script
    # signs in with the device-code flow and requests the upload token itself.
    [string]$EnvironmentUrl,
    [string]$TenantId,
    [string]$ClientId,

    # Services the upload token may be requested for (app IDs, then URL identifiers). Each is
    # tried in order until the upload endpoint accepts the token.
    [string[]]$UploadResource = @(
        '475226c6-020e-4fb2-8a90-7a972cbfc1d4',
        'fe053c5f-3692-4f14-aef2-ee34fc081cae',
        'https://service.powerapps.com',
        'https://apihub.azure.com'
    )
)

# Checks before running script

if ($ScreeningId -eq [guid]::Empty) {
    Write-Error 'ScreeningId must not be empty.'
    exit 1
}

$files = @(
    if ($PSCmdlet.ParameterSetName -eq 'Folder') {
        if (-not (Test-Path -LiteralPath $FolderPath -PathType Container)) {
            Write-Error "Folder '$FolderPath' not found."
            exit 1
        }
        Get-ChildItem -LiteralPath $FolderPath -File
    }
    else {
        foreach ($path in $FilePath) {
            $matched = @(Get-Item -Path $path -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer })
            if ($matched.Count -eq 0) {
                Write-Error "No file matches '$path'."
                exit 1
            }
            $matched
        }
    }
)

if ($files.Count -eq 0) {
    Write-Error 'No files to upload.'
    exit 1
}

if (-not $PSCmdlet.ShouldProcess("screening $ScreeningId", "Upload $($files.Count) file(s)")) {
    return
}

# Token

function Get-TokenInfo {
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][string]$Token)

    $parts = $Token.Split('.')
    if ($parts.Count -ne 3) {
        throw 'not a token (expected three dot-separated parts)'
    }
    $payload = $parts[1].Replace('-', '+').Replace('_', '/')
    while ($payload.Length % 4) { $payload += '=' }
    $claims = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json

    $expires = [DateTimeOffset]::UtcNow.AddMinutes(55)
    if ($claims.exp) { $expires = [DateTimeOffset]::FromUnixTimeSeconds([int64]$claims.exp) }
    if ($expires -le [DateTimeOffset]::UtcNow) {
        throw "token expired at $($expires.LocalDateTime)"
    }

    return [pscustomobject]@{ Name = $Name; Token = $Token; Claims = $claims; Expires = $expires.AddMinutes(-2) }
}

function Get-ErrorText {
    param([Parameter(Mandatory)]$ErrorRecord)

    $text = $ErrorRecord.Exception.Message
    if (-not [string]::IsNullOrWhiteSpace($ErrorRecord.ErrorDetails.Message)) {
        $text += " $($ErrorRecord.ErrorDetails.Message)"
    }
    return $text
}

$pastedToken = $null
$refreshToken = $null
$haveLogin = -not ([string]::IsNullOrWhiteSpace($EnvironmentUrl) -or [string]::IsNullOrWhiteSpace($TenantId) -or [string]::IsNullOrWhiteSpace($ClientId))

if (-not [string]::IsNullOrWhiteSpace($BearerToken)) {
    $pastedToken = $BearerToken
}
elseif ($haveLogin) {
    if (-not ([System.Uri]::IsWellFormedUriString($EnvironmentUrl, [System.UriKind]::Absolute))) {
        Write-Error "EnvironmentUrl '$EnvironmentUrl' is not a valid URL."
        exit 1
    }

    # Same device-code login as Run-JMeter-Tests.ps1, plus offline_access so the sign-in can
    # be exchanged for tokens for other services without asking you to sign in again.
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

    $interval = [int]$deviceResponse.interval
    while ($null -eq $refreshToken) {
        Start-Sleep -Seconds $interval
        try {
            $tokenResponse = Invoke-RestMethod `
                -Method POST `
                -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
                -Body $tokenBody `
                -ContentType 'application/x-www-form-urlencoded' `
                -ErrorAction Stop
            $refreshToken = $tokenResponse.refresh_token
            if ($null -eq $refreshToken) {
                Write-Error 'Login did not return a refresh token, so a token for the upload service cannot be requested.'
                exit 1
            }
        }
        catch {
            $err = ($_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue).error
            if ($err -eq 'authorization_pending') { continue }
            elseif ($err -eq 'slow_down') { $interval += 5; continue }
            elseif ($err -eq 'authorization_declined') { Write-Error 'Login was declined.'; exit 1 }
            elseif ($err -eq 'expired_token') { Write-Error 'Device code expired.'; exit 1 }
            else { Write-Error $_; exit 1 }
        }
    }

    Write-Host 'Authenticated successfully.'
}
else {
    $secureToken = Read-Host -Prompt 'Paste the app token (authorization header value)' -AsSecureString
    $pastedToken = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($secureToken))
}

$pastedInfo = $null
if ($pastedToken) {
    $cleaned = ($pastedToken -replace '^\s*(authorization:\s*)?(bearer\s+)?', '').Trim().Trim('"')
    try {
        $pastedInfo = Get-TokenInfo -Name 'the pasted token' -Token $cleaned
    }
    catch {
        Write-Error "The pasted token is not usable: $($_.Exception.Message). Copy a fresh, full value of the app's `"authorization`" request header."
        exit 1
    }
}

function Get-UploadToken {
    param([Parameter(Mandatory)][string]$Name)

    if ($pastedInfo) { return $pastedInfo }

    $response = Invoke-RestMethod `
        -Method POST `
        -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
        -Body @{
        grant_type    = 'refresh_token'
        client_id     = $ClientId
        refresh_token = $script:refreshToken
        scope         = ($Name.TrimEnd('/') + '/.default offline_access')
    } `
        -ContentType 'application/x-www-form-urlencoded' `
        -ErrorAction Stop
    if ($response.refresh_token) { $script:refreshToken = $response.refresh_token }
    return Get-TokenInfo -Name $Name -Token $response.access_token
}

# Upload

$uri = 'https://power-apis-usgov001-public.azure-apihub.us/invoke'

# Same headers the app sends in upload_File.har; identifiers for the user and tenant
# come from the token so they always match it.
$headers = @{
    origin                       = 'https://apps.gov.powerapps.us'
    referer                      = 'https://apps.gov.powerapps.us/'
    'x-ms-client-app-id'         = '/providers/Microsoft.PowerApps/apps/c47bba89-620f-4843-a366-67d61f496077'
    'x-ms-client-environment-id' = '/providers/Microsoft.PowerApps/environments/cd41fbce-ad08-eda4-a992-1fe9de5a00f5'
    'x-ms-client-session-id'     = [guid]::NewGuid().ToString()
    'x-ms-licensecategorization' = 'PREMIUM40K'
    'x-ms-licensecontext'        = 'POWERAPPS'
    'x-ms-request-method'        = 'POST'
    'x-ms-request-url'           = '/apim/logicflows/c9c926dde411767c065523d85bcded3e-16a8771901c492b0/triggers/manual/run?api-version=2015-02-01-preview'
    'x-ms-user-agent'            = 'PowerApps/3.26112.11 (Web Player; AppName=c47bba89-620f-4843-a366-67d61f496077)'
}

$candidates = if ($pastedInfo) { @($pastedInfo.Name) } else { @($UploadResource) }
$workingName = $null
$current = $null
$tokenFailures = [System.Collections.Generic.List[string]]::new()
$succeeded = 0
$failed = 0

foreach ($file in $files) {
    $body = [ordered]@{
        text   = $ScreeningId.ToString()
        text_1 = $District
        file   = [ordered]@{
            name         = $file.Name
            contentBytes = [Convert]::ToBase64String([IO.File]::ReadAllBytes($file.FullName))
        }
    } | ConvertTo-Json -Compress
    $bodyBytes = [Text.Encoding]::UTF8.GetBytes($body)

    $outcome = 'noToken'
    $fileError = $null
    $names = if ($workingName) { @($workingName) } else { $candidates }

    foreach ($name in $names) {
        if (-not $current -or $current.Name -ne $name -or [DateTimeOffset]::UtcNow -ge $current.Expires) {
            try {
                $current = Get-UploadToken -Name $name
            }
            catch {
                $tokenFailures.Add("${name}: $(Get-ErrorText $_)")
                $current = $null
                continue
            }
        }

        $headers['Authorization'] = "Bearer $($current.Token)"
        $headers['x-ms-client-tenant-id'] = $(if ($current.Claims.tid) { $current.Claims.tid } else { 'b397c653-5b19-463f-b9fc-af658ded9128' })
        if ($current.Claims.oid) { $headers['x-ms-client-object-id'] = $current.Claims.oid }
        $headers['x-ms-client-request-id'] = [guid]::NewGuid().ToString()

        try {
            Invoke-RestMethod -Method POST -Uri $uri -Headers $headers `
                -ContentType 'application/json' -Body $bodyBytes -ErrorAction Stop | Out-Null
            $workingName = $name
            $outcome = 'uploaded'
            break
        }
        catch {
            $errorText = Get-ErrorText $_
            if (-not $workingName -and $errorText -match 'Token validation failed|Bad authorization token') {
                $tokenFailures.Add("${name}: upload service rejected the token: $errorText")
                continue
            }
            $outcome = 'failed'
            $fileError = $errorText
            break
        }
    }

    if ($outcome -eq 'noToken') {
        Write-Error ("Could not get a token the upload service accepts. Tried:`n" + ($tokenFailures -join "`n") +
            "`nAs a fallback pass the token the app itself uses with -BearerToken (see the top of this script).")
        exit 1
    }
    elseif ($outcome -eq 'failed') {
        $failed++
        Write-Warning "Failed: $($file.Name) - $fileError"
    }
    else {
        if ($succeeded -eq 0) {
            Write-Host "Upload token accepted ($workingName). Audience: $($current.Claims.aud)"
        }
        $succeeded++
        Write-Host "Uploaded: $($file.Name)"
    }
}

Write-Host ''
Write-Host "Done. Uploaded $succeeded of $($files.Count) file(s) to screening $ScreeningId."
if ($failed -gt 0) {
    Write-Warning "$failed file(s) failed."
    exit 1
}
