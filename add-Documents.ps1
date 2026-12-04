# Uploads local files using the Power App's captured document-upload flow.
#
# Example:
# .\Add-Documents-to-Screening.ps1 -HarPath .\upload_File.har `
#     -ScreeningId '00000000-0000-0000-0000-000000000000' `
#     -District 'Philadelphia' -FilePath .\0001.txt, .\0002.txt
#
# The HAR must contain a successful upload request from the target environment.
# If its authentication headers were omitted or have expired, supply current
# authentication headers with -AuthenticationHeaders; do not put them in this file.

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$HarPath,

    [Parameter(Mandatory)]
    [guid]$ScreeningId,

    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string]$District,

    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string[]]$FilePath,

    [hashtable]$AuthenticationHeaders = @{}
)

$ErrorActionPreference = 'Stop'

if ($ScreeningId -eq [guid]::Empty) {
    throw 'ScreeningId must not be empty.'
}
if ([string]::IsNullOrWhiteSpace($District)) {
    throw 'District must not be blank.'
}

$files = foreach ($path in $FilePath) {
    $item = Get-Item -LiteralPath $path -ErrorAction Stop
    if ($item.PSIsContainer) {
        throw "'$path' is not a file."
    }
    $item
}
$duplicates = @($files | Group-Object Name | Where-Object Count -gt 1)
if ($duplicates.Count -gt 0) {
    throw "File names must be unique: $(($duplicates.Name) -join ', ')."
}

$har = Get-Content -LiteralPath $HarPath -Raw -ErrorAction Stop | ConvertFrom-Json
$matches = @(
    foreach ($entry in $har.log.entries) {
        if ($entry.request.method -ne 'POST' -or $entry.response.status -ne 200) { continue }
        $uri = $null
        if (-not [uri]::TryCreate($entry.request.url, [UriKind]::Absolute, [ref]$uri)) { continue }
        if ($uri.Scheme -ne 'https' -or $uri.Host -ne 'power-apis-usgov001-public.azure-apihub.us' -or $uri.AbsolutePath -ne '/invoke') { continue }
        if ([string]::IsNullOrWhiteSpace($entry.request.postData.text)) { continue }
        try {
            $body = $entry.request.postData.text | ConvertFrom-Json -ErrorAction Stop
        }
        catch {
            continue
        }
        if ($null -ne $body.file -and
            $null -ne $body.file.PSObject.Properties['name'] -and
            $null -ne $body.file.PSObject.Properties['contentBytes'] -and
            $null -ne $body.PSObject.Properties['text'] -and
            $null -ne $body.PSObject.Properties['text_1']) {
            $entry
        }
    }
)
if ($matches.Count -ne 1) {
    throw "Expected one successful document-upload request in the HAR; found $($matches.Count)."
}

$request = $matches[0].request
$headers = @{}
$allowedHeaders = @(
    'authorization', 'cookie', 'origin', 'referer',
    'x-ms-client-app-id', 'x-ms-client-environment-id', 'x-ms-client-object-id',
    'x-ms-client-session-id', 'x-ms-client-tenant-id', 'x-ms-licensecategorization',
    'x-ms-licensecontext', 'x-ms-request-method', 'x-ms-request-url', 'x-ms-user-agent'
)
foreach ($header in $request.headers) {
    if ($header.name -in $allowedHeaders) {
        $headers[$header.name] = $header.value
    }
}
if ($headers['x-ms-request-method'] -ne 'POST' -or
    $headers['x-ms-request-url'] -notmatch '^/apim/logicflows/[^/?]+/triggers/manual/run\?api-version=[^&]+$') {
    throw 'The captured upload flow request is missing its expected target or method.'
}
foreach ($name in $AuthenticationHeaders.Keys) {
    if ($name -notin @('Authorization', 'Cookie')) {
        throw "Unsupported authentication header '$name'. Use Authorization or Cookie."
    }
    $headers[$name] = $AuthenticationHeaders[$name]
}
if (-not $headers['Authorization'] -and -not $headers['Cookie']) {
    Write-Warning 'The capture has no authentication headers. If the request is rejected, provide current headers with -AuthenticationHeaders.'
}

foreach ($file in $files) {
    if ($PSCmdlet.ShouldProcess("$ScreeningId / $($file.Name)", 'Upload document')) {
        $content = [Convert]::ToBase64String([IO.File]::ReadAllBytes($file.FullName))
        $body = @{
            text   = $ScreeningId.ToString()
            text_1 = $District
            file   = @{
                name         = $file.Name
                contentBytes = $content
            }
        } | ConvertTo-Json -Depth 4 -Compress

        $headers['x-ms-client-request-id'] = [guid]::NewGuid().ToString()
        try {
            Invoke-RestMethod -Method Post -Uri $request.url -Headers $headers `
                -ContentType 'application/json' -Body ([Text.Encoding]::UTF8.GetBytes($body)) `
                -ErrorAction Stop | Out-Null
        }
        catch {
            throw "Upload request failed for '$($file.FullName)': $($_.Exception.Message)"
        }
        Write-Host "Upload request completed: $($file.Name)"
    }
}
