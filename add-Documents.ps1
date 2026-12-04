# Attaches local files to a screening in Dynamics as notes (annotations), using the same
# device-code login and Dataverse Web API calls as Run-JMeter-Tests.ps1 / initiateScreening_STAGE.jmx.
#
# Example usage:
# .\Add-Documents-to-Screening.ps1 -EnvironmentUrl "https://p365fedscreenqa.crm9.dynamics.com" `
#     -TenantId "YOUR_TENANT_ID" -ClientId "YOUR_CLIENT_ID" `
#     -ScreeningId "00000000-0000-0000-0000-000000000000" `
#     -FolderPath "C:\Documents\Files"
#
# Use -FilePath .\0001.txt, .\0002.txt (wildcards allowed) instead of -FolderPath for specific files.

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

    [Parameter(Mandatory, ParameterSetName = 'Files')]
    [ValidateNotNullOrEmpty()]
    [string[]]$FilePath,

    [Parameter(Mandatory, ParameterSetName = 'Folder')]
    [ValidateNotNullOrEmpty()]
    [string]$FolderPath,

    [string]$EntityPath = 'cr9da_fsn_screeningses',

    # Logical name of the screening table, used to look up the note's "regarding" lookup.
    [string]$EntityLogicalName = 'cr9da_fsn_screeningses',

    # Skips the metadata lookup if you already know the lookup's navigation property name.
    [string]$NavigationProperty
)

# Checks before running script

if (-not ([System.Uri]::IsWellFormedUriString($EnvironmentUrl, [System.UriKind]::Absolute))) {
    Write-Error "EnvironmentUrl '$EnvironmentUrl' is not a valid URL."
    exit 1
}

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

$mimeTypes = @{
    '.txt'  = 'text/plain'
    '.csv'  = 'text/csv'
    '.pdf'  = 'application/pdf'
    '.doc'  = 'application/msword'
    '.docx' = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    '.xls'  = 'application/vnd.ms-excel'
    '.xlsx' = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    '.png'  = 'image/png'
    '.jpg'  = 'image/jpeg'
    '.jpeg' = 'image/jpeg'
}

if (-not $PSCmdlet.ShouldProcess("screening $ScreeningId", "Upload $($files.Count) file(s)")) {
    return
}

# Authentication

$scope = $EnvironmentUrl.TrimEnd('/') + '/.default'

# Request device code
$deviceResponse = Invoke-RestMethod `
    -Method POST `
    -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/devicecode" `
    -Body @{ client_id = $ClientId; scope = $scope } `
    -ContentType 'application/x-www-form-urlencoded'

Write-Host $deviceResponse.message
Write-Host ''

# Keep contacting the server until login is done
$tokenBody = @{
    grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
    client_id   = $ClientId
    device_code = $deviceResponse.device_code
}

$accessToken = $null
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

# Upload

$uri = $EnvironmentUrl.TrimEnd('/') + '/api/data/v9.0/annotations'
$headers = @{
    Authorization      = "Bearer $accessToken"
    Accept             = 'application/json'
    'OData-MaxVersion' = '4.0'
    'OData-Version'    = '4.0'
}

# The note's "regarding" lookup is named after the relationship's schema name, whose casing
# for custom tables can't be derived from the logical name, so read it from the metadata.
if (-not $NavigationProperty) {
    $metadataUri = $EnvironmentUrl.TrimEnd('/') + "/api/data/v9.0/EntityDefinitions(LogicalName='annotation')/ManyToOneRelationships?`$select=ReferencedEntity,ReferencingAttribute,ReferencingEntityNavigationPropertyName"
    try {
        $relationships = (Invoke-RestMethod -Method GET -Uri $metadataUri -Headers $headers -ErrorAction Stop).value
    }
    catch {
        Write-Error "Could not read note relationships: $($_.Exception.Message) $($_.ErrorDetails.Message)"
        exit 1
    }

    $match = @($relationships | Where-Object {
            $_.ReferencedEntity -in @($EntityLogicalName, $EntityPath) -and $_.ReferencingAttribute -eq 'objectid'
        })
    if ($match.Count -eq 0) {
        $available = ($relationships | Where-Object { $_.ReferencingAttribute -eq 'objectid' } |
            ForEach-Object { $_.ReferencedEntity }) -join ', '
        Write-Error "Notes are not linked to table '$EntityLogicalName'. Tables notes can attach to: $available. Check -EntityLogicalName, and that Notes are enabled on the screening table."
        exit 1
    }
    $NavigationProperty = $match[0].ReferencingEntityNavigationPropertyName
}
Write-Host "Linking notes through lookup '$NavigationProperty'."

$succeeded = 0
$failed = 0

foreach ($file in $files) {
    $mimeType = $mimeTypes[$file.Extension.ToLowerInvariant()]
    if (-not $mimeType) { $mimeType = 'application/octet-stream' }

    $note = @{
        subject      = $file.Name
        filename     = $file.Name
        mimetype     = $mimeType
        documentbody = [Convert]::ToBase64String([IO.File]::ReadAllBytes($file.FullName))
        "$NavigationProperty@odata.bind" = "/$EntityPath($($ScreeningId.ToString()))"
    }

    try {
        Invoke-RestMethod `
            -Method POST `
            -Uri $uri `
            -Headers $headers `
            -ContentType 'application/json' `
            -Body ([Text.Encoding]::UTF8.GetBytes(($note | ConvertTo-Json))) `
            -ErrorAction Stop | Out-Null
        $succeeded++
        Write-Host "Uploaded: $($file.Name)"
    }
    catch {
        $failed++
        Write-Warning "Failed: $($file.Name) - $($_.Exception.Message) $($_.ErrorDetails.Message)"
    }
}

Write-Host ''
Write-Host "Done. Uploaded $succeeded of $($files.Count) file(s) to screening $ScreeningId."
if ($failed -gt 0) {
    Write-Warning "$failed file(s) failed."
    exit 1
}
