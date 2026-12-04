# Uploads local files to a screening using the DEV Power App's document-upload flow.
#
# Example:
# .\Add-Documents-to-Screening.ps1 -ScreeningId '00000000-0000-0000-0000-000000000000' `
#     -District 'Philadelphia' -FilePath .\0001.txt, .\0002.txt
# .\Add-Documents-to-Screening.ps1 -ScreeningId '00000000-0000-0000-0000-000000000000' `
#     -District 'Philadelphia' -FolderPath C:\Documents\Files
#
# FilePath also accepts wildcards. FolderPath uploads files directly in that folder.
# If authentication is required, supply current Authorization or Cookie headers
# with -AuthenticationHeaders; do not put credentials in this file.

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

    [hashtable]$AuthenticationHeaders = @{}
)

$ErrorActionPreference = 'Stop'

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
foreach ($name in $AuthenticationHeaders.Keys) {
    if ($name -notin @('Authorization', 'Cookie')) {
        throw "Unsupported authentication header '$name'. Use Authorization or Cookie."
    }
    $headers[$name] = $AuthenticationHeaders[$name]
}
if (-not $headers['Authorization'] -and -not $headers['Cookie']) {
    Write-Warning 'No authentication headers supplied. If the request is rejected, provide current headers with -AuthenticationHeaders.'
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
            Invoke-RestMethod -Method Post -Uri $requestUri -Headers $headers `
                -ContentType 'application/json' -Body ([Text.Encoding]::UTF8.GetBytes($body)) `
                -ErrorAction Stop | Out-Null
        }
        catch {
            throw "Upload request failed for '$($file.FullName)': $($_.Exception.Message)"
        }
        Write-Host "Upload request completed: $($file.Name)"
    }
}
