#requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateSet('Inventory','Pilot','Full')]
    [string]$Mode = 'Pilot',
    [ValidateRange(1,2147483647)][int]$PilotCount = 5,
    [ValidatePattern('^[A-Za-z0-9_][A-Za-z0-9_.-]*:$')]
    [string]$GoogleRemote = 'gdrive:',
    [ValidateNotNullOrEmpty()][string]$DestinationRoot = 'OneDrive Migration',
    [string]$RclonePath = 'rclone.exe',
    [ValidatePattern('^[a-zA-Z0-9_-]{1,60}$')][string]$ProfileName = 'default',
    [switch]$CreateEmptyFolders
)

$ErrorActionPreference = 'Stop'
function Assert-MigrationPath([string]$Path) {
    foreach ($segment in $Path.Split('/')) {
        if (!$segment.Trim() -or $segment -in '.', '..' -or $segment -match '[\\:\x00-\x1f"]') {
            throw 'Unsafe or empty path segment. Check destination and source names.'
        }
    }
}
Assert-MigrationPath $DestinationRoot
if ($Mode -ne 'Inventory') {
    $Rclone = (Get-Command -Name $RclonePath -CommandType Application -ErrorAction Stop | Select-Object -First 1).Source
}
$WorkRoot = Join-Path $env:LOCALAPPDATA "OneDriveToGoogleDrive\job-$ProfileName"
$ManifestPath   = Join-Path $WorkRoot "manifest.json"
$ProgressPath   = Join-Path $WorkRoot "progress.jsonl"
$ErrorLogPath   = Join-Path $WorkRoot "errors.log"
$CurrentPath    = Join-Path $WorkRoot "current.json"

$TempRoot = $WorkRoot
$TempFile       = Join-Path $TempRoot "payload.part"

New-Item -ItemType Directory -Force -Path $WorkRoot | Out-Null
$lock = [IO.File]::Open((Join-Path $WorkRoot 'job.lock'), 'OpenOrCreate','Write','None')
try {
# ------------------------------------------------------------
# Microsoft Graph authentication
# ------------------------------------------------------------

$script:GraphToken = $null
# Windows PowerShell 5.1 does not always pre-load System.Net.Http.
# Load the .NET Framework assembly explicitly before constructing its types.
Add-Type -AssemblyName System.Net.Http
$script:HttpClient = New-Object System.Net.Http.HttpClient
$script:HttpClient.Timeout = [TimeSpan]::FromMinutes(30)

# Used only to obtain the short-lived URL behind Graph's /content redirect.
# Automatic redirect must be off here so the URL can be reused for Range resume.
$redirectHandler = New-Object System.Net.Http.HttpClientHandler
$redirectHandler.AllowAutoRedirect = $false
$script:GraphRedirectClient = New-Object System.Net.Http.HttpClient($redirectHandler)
$script:GraphRedirectClient.Timeout = [TimeSpan]::FromMinutes(2)

function Read-GraphToken {
    $secure = Read-Host "Paste the Microsoft Graph access token LOCALLY (input is hidden)" -AsSecureString
    $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    try {
        $script:GraphToken = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr)
    }
    finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
    }
}

function Invoke-GraphJson {
    param([Parameter(Mandatory)][string]$Uri)

    if ($Uri -notmatch '^https://graph\.microsoft\.com/v1\.0/') { throw "Unexpected Graph host." }
    for ($attempt = 1; $attempt -le 8; $attempt++) {
        $request = New-Object System.Net.Http.HttpRequestMessage(
            [System.Net.Http.HttpMethod]::Get, $Uri
        )
        $request.Headers.Authorization =
            New-Object System.Net.Http.Headers.AuthenticationHeaderValue(
                "Bearer", $script:GraphToken
            )

        try {
            $response = $script:HttpClient.SendAsync(
                $request,
                [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead
            ).GetAwaiter().GetResult()

            $status = [int]$response.StatusCode
            $success = $response.IsSuccessStatusCode

            if ($status -eq 401) {
                $response.Dispose()
                Write-Warning "Graph token expired/invalid."
                Read-GraphToken
                continue
            }

            if ($status -eq 429 -or $status -ge 500) {
                $response.Dispose()
                $delay = [Math]::Min(60, [Math]::Pow(2, $attempt))
                Write-Warning "Graph HTTP $status. Retrying in $delay seconds..."
                Start-Sleep -Seconds $delay
                continue
            }

            $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            $response.Dispose()

            if (-not $success) {
                throw "Graph HTTP $status : $body"
            }

            return ($body | ConvertFrom-Json)
        }
        catch {
            if ($attempt -eq 8) { throw }

            $delay = [Math]::Min(60, [Math]::Pow(2, $attempt))
            Write-Warning "Graph request failed: $($_.Exception.Message)"
            Write-Warning "Retrying in $delay seconds..."
            Start-Sleep -Seconds $delay
        }
        finally {
            $request.Dispose()
        }
    }
    throw "Graph retries exhausted. Resume later."
}

function Get-GraphContentDownloadUrl {
    param([Parameter(Mandatory)][string]$ItemId)

    $encodedItemId = [Uri]::EscapeDataString($ItemId)
    $request = New-Object System.Net.Http.HttpRequestMessage(
        [System.Net.Http.HttpMethod]::Get,
        "https://graph.microsoft.com/v1.0/me/drive/items/$encodedItemId/content"
    )
    $request.Headers.Authorization =
        New-Object System.Net.Http.Headers.AuthenticationHeaderValue(
            "Bearer", $script:GraphToken
        )

    try {
        $response = $script:GraphRedirectClient.SendAsync(
            $request,
            [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead
        ).GetAwaiter().GetResult()

        try {
            if ([int]$response.StatusCode -ge 300 -and
                [int]$response.StatusCode -lt 400 -and
                $response.Headers.Location) {
                return $response.Headers.Location.AbsoluteUri
            }

            throw "Graph content redirect failed (HTTP $([int]$response.StatusCode))."
        }
        finally {
            $response.Dispose()
        }
    }
    finally {
        $request.Dispose()
    }
}

# ------------------------------------------------------------
# Download one file.
#
# Important: if a partial .part file exists for this item,
# request a fresh Graph download URL and resume with HTTP Range.
# Microsoft Graph supports Range requests on the preauthenticated
# download URL.
# ------------------------------------------------------------

function Download-GraphFile {
    param(
        [Parameter(Mandatory)][string]$ItemId,
        [Parameter(Mandatory)][string]$Destination,
        [Parameter(Mandatory)][Int64]$ExpectedSize
    )

    for ($attempt = 1; $attempt -le 8; $attempt++) {

        [Int64]$existing = 0
        if (Test-Path $Destination) {
            $existing = (Get-Item $Destination).Length
        }

        if ($existing -gt $ExpectedSize) {
            Remove-Item -Force $Destination
            $existing = 0
        }

        if ($existing -eq $ExpectedSize -and $ExpectedSize -gt 0) {
            Write-Host "A complete temporary download already exists; hashing it..."
            $md5 = [System.Security.Cryptography.MD5]::Create()
            $fs = New-Object System.IO.FileStream(
                $Destination,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read,
                [System.IO.FileShare]::Read,
                1048576,
                [System.IO.FileOptions]::SequentialScan
            )
            try {
                $buffer = New-Object byte[] 1048576
                while (($read = $fs.Read($buffer,0,$buffer.Length)) -gt 0) {
                    [void]$md5.TransformBlock($buffer,0,$read,$buffer,0)
                }
                [void]$md5.TransformFinalBlock([byte[]]@(),0,0)
            }
            finally {
                $fs.Dispose()
            }

            $hash = ([BitConverter]::ToString($md5.Hash)).Replace("-","").ToLowerInvariant()
            $md5.Dispose()

            return [PSCustomObject]@{ Size = $existing; Md5 = $hash }
        }

        try {
            # Get a fresh, short-lived preauthenticated download URL.
            $encodedSelect = [Uri]::EscapeDataString(
                "id,@microsoft.graph.downloadUrl"
            )
            $itemInfo = Invoke-GraphJson `
                "https://graph.microsoft.com/v1.0/me/drive/items/$([Uri]::EscapeDataString($ItemId))?%24select=$encodedSelect"

            $downloadUrl = $itemInfo.'@microsoft.graph.downloadUrl'
            if ([string]::IsNullOrWhiteSpace($downloadUrl)) {
                # Some business OneDrive responses omit the optional
                # downloadUrl field. /content reliably returns a redirect
                # to an equivalent short-lived URL.
                $downloadUrl = Get-GraphContentDownloadUrl -ItemId $ItemId
            }

            if ($downloadUrl -notmatch '^https://') { throw 'Expected HTTPS download.' }
            $request = New-Object System.Net.Http.HttpRequestMessage(
                [System.Net.Http.HttpMethod]::Get, $downloadUrl
            )

            if ($existing -gt 0) {
                [void]$request.Headers.TryAddWithoutValidation("Range", "bytes=$existing-")
                Write-Host "Resuming download at byte $existing..."
            }
            else {
                Write-Host "Starting download..."
            }

            $response = $script:HttpClient.SendAsync(
                $request,
                [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead
            ).GetAwaiter().GetResult()

            $status = [int]$response.StatusCode

            if ($status -notin 200,206 -or
                ($status -eq 206 -and ($null -eq $response.Content.Headers.ContentRange -or
                 $response.Content.Headers.ContentRange.From -ne $existing))) {
                $response.Dispose()
                throw "Download URL returned HTTP $status."
            }

            # If the server ignored Range and returned 200, restart from zero.
            if ($existing -gt 0 -and $status -eq 200) {
                Write-Warning "Server ignored Range; restarting this file from byte 0."
                $existing = 0
                Remove-Item -Force -ErrorAction SilentlyContinue $Destination
            }

            $append = ($existing -gt 0 -and $status -eq 206)

            $mode = if ($append) {
                [System.IO.FileMode]::Append
            } else {
                [System.IO.FileMode]::Create
            }

            $inputStream = $response.Content.ReadAsStreamAsync().GetAwaiter().GetResult()

            $outputStream = New-Object System.IO.FileStream(
                $Destination,
                $mode,
                [System.IO.FileAccess]::Write,
                [System.IO.FileShare]::None,
                1048576,
                [System.IO.FileOptions]::SequentialScan
            )

            try {
                $buffer = New-Object byte[] 1048576
                while (($read = $inputStream.Read($buffer,0,$buffer.Length)) -gt 0) {
                    $outputStream.Write($buffer,0,$read)
                }
                $outputStream.Flush()
            }
            finally {
                $outputStream.Dispose()
                $inputStream.Dispose()
                $response.Dispose()
                $request.Dispose()
            }

            [Int64]$total = (Get-Item $Destination).Length

            if ($total -ne $ExpectedSize) {
                throw "Partial download: expected $ExpectedSize bytes, currently have $total bytes."
            }

            # Compute MD5 after the complete download.
            $md5 = [System.Security.Cryptography.MD5]::Create()
            $fs = New-Object System.IO.FileStream(
                $Destination,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read,
                [System.IO.FileShare]::Read,
                1048576,
                [System.IO.FileOptions]::SequentialScan
            )

            try {
                $buffer = New-Object byte[] 1048576
                while (($read = $fs.Read($buffer,0,$buffer.Length)) -gt 0) {
                    [void]$md5.TransformBlock($buffer,0,$read,$buffer,0)
                }
                [void]$md5.TransformFinalBlock([byte[]]@(),0,0)
            }
            finally {
                $fs.Dispose()
            }

            $hash = ([BitConverter]::ToString($md5.Hash)).Replace("-","").ToLowerInvariant()
            $md5.Dispose()

            return [PSCustomObject]@{ Size = $total; Md5 = $hash }
        }
        catch {
            Write-Warning "Download attempt $attempt failed: $($_.Exception.Message)"

            # IMPORTANT: do NOT delete Destination.
            # It is deliberately kept so the next attempt/run can resume.
            if ($attempt -eq 8) {
                throw
            }

            $delay = [Math]::Min(60, [Math]::Pow(2, $attempt))
            Write-Warning "Keeping partial file and retrying in $delay seconds..."
            Start-Sleep -Seconds $delay
        }
    }
}

# ------------------------------------------------------------
# rclone helpers
# ------------------------------------------------------------

function Invoke-Rclone {
    param([Parameter(Mandatory)][string[]]$Arguments)

    & $Rclone @Arguments
    $code = $LASTEXITCODE

    if ($code -ne 0) {
        throw "rclone failed with exit code $code"
    }
}

function Get-RcloneJson {
    param([Parameter(Mandatory)][string]$RemotePath)

    $output = & $Rclone lsjson $RemotePath --metadata --hash --stat --log-level ERROR
    $code = $LASTEXITCODE
    if ($code -in 3,4) { return $null }
    if ($code -ne 0 -or !$output) { throw "Destination lookup failed ($code)." }
    return ($output -join "`n") | ConvertFrom-Json
}

function DatesEqual {
    param([string]$A, [string]$B)

    if ([string]::IsNullOrWhiteSpace($A) -or
        [string]::IsNullOrWhiteSpace($B)) {
        return $false
    }

    $aUtc = ([DateTimeOffset]::Parse($A)).UtcDateTime
    $bUtc = ([DateTimeOffset]::Parse($B)).UtcDateTime

    return ([Math]::Abs(($aUtc - $bUtc).TotalMilliseconds) -le 5)
}

function Test-GoogleFile {
    param([Parameter(Mandatory)]$Item, [string]$ExpectedHash)

    $dest = "$GoogleRemote$DestinationRoot/$($Item.relativePath)"
    $info = Get-RcloneJson $dest

    if (-not $info) { return $false }
    if ($info.IsDir -or !$ExpectedHash -or $info.Hashes.MD5 -ne $ExpectedHash) {
        throw "Destination conflict or missing MD5. Inspect the file before resuming."
    }
    if ([Int64]$info.Size -ne [Int64]$Item.size) { throw "Destination size mismatch." }

    if (-not (DatesEqual $info.Metadata.btime $Item.createdDateTime)) {
        throw "Destination timestamp mismatch."
    }

    if (-not (DatesEqual $info.Metadata.mtime $Item.lastModifiedDateTime)) {
        throw "Destination timestamp mismatch."
    }

    return $true
}

function Write-ProgressRecord {
    param(
        $Item,
        [string]$Status,
        [string]$Md5 = "",
        [string]$ErrorMessage = ""
    )

    $record = [PSCustomObject]@{
        utc      = [DateTime]::UtcNow.ToString("o")
        id       = $Item.id
        path     = $Item.relativePath
        size     = [Int64]$Item.size
        created  = $Item.createdDateTime
        modified = $Item.lastModifiedDateTime
        md5      = $Md5
        status   = $Status
        error    = $ErrorMessage
    }

    ($record | ConvertTo-Json -Compress) |
        Add-Content -Encoding UTF8 $ProgressPath
}

# ------------------------------------------------------------
# Token
# ------------------------------------------------------------

Read-GraphToken

# ------------------------------------------------------------
# Graph preflight
# ------------------------------------------------------------

Write-Host "`nChecking Microsoft Graph..." -ForegroundColor Cyan

$drive = Invoke-GraphJson `
    "https://graph.microsoft.com/v1.0/me/drive?%24select=id,name,driveType,quota"

$root = Invoke-GraphJson `
    "https://graph.microsoft.com/v1.0/me/drive/root?%24select=id,name"

Write-Host "OneDrive : $($drive.name)"
Write-Host "Type     : $($drive.driveType)"
Write-Host "Drive ID : $($drive.id)"
Write-Host "Root ID  : $($root.id)"

# ------------------------------------------------------------
# Manifest
#
# Initial delta enumeration is saved locally. If the migration is
# interrupted, the manifest is reused; no need to enumerate again.
# ------------------------------------------------------------

$binding = Join-Path $WorkRoot 'binding.json'
$identity = @($drive.id, $GoogleRemote, $DestinationRoot) | ConvertTo-Json -Compress
if (Test-Path $binding) {
    if ((Get-Content -Raw $binding).Trim() -cne $identity) {
        throw 'Source or destination changed. Choose a new -ProfileName.'
    }
} else {
    Set-Content -Path $binding -Value $identity -Encoding UTF8
}

if (Test-Path $ManifestPath) {
    Write-Host "`nExisting manifest found. Reusing it." -ForegroundColor Green
    $manifest = Get-Content -Raw $ManifestPath | ConvertFrom-Json
}
else {
    Write-Host "`nEnumerating OneDrive with Graph delta..." -ForegroundColor Cyan

    $next = 'https://graph.microsoft.com/v1.0/me/drive/root/delta?%24select=id,name,size,createdDateTime,lastModifiedDateTime,file,folder,parentReference,deleted,package,remoteItem'
    $items = @{}
    while ($next) {
        $page = Invoke-GraphJson $next
        foreach ($entry in $page.value) {
            if ($entry.deleted) { $items.Remove($entry.id) }
            elseif ($entry.id -ne $root.id) { $items[$entry.id] = $entry }
        }
        $next = $page.'@odata.nextLink'
    }
    if (!$page.'@odata.deltaLink') { throw 'Incomplete Graph inventory.' }

    # Delta can omit parent paths. Resolve IDs after all pages arrive.
    $manifest = @(foreach ($entry in $items.Values) {
        if ($entry.remoteItem -or $entry.package -or (!$entry.file -and !$entry.folder)) {
            Write-Warning "Skipping unsupported item $($entry.name)"
            continue
        }
        $path = $entry.name
        $parent = $entry.parentReference.id
        $seen = @{}
        while ($parent -ne $root.id) {
            if (!$parent -or !$items[$parent] -or $seen[$parent]) { throw 'Missing or cyclic parent.' }
            $seen[$parent] = $true
            $path = "$($items[$parent].name)/$path"
            $parent = $items[$parent].parentReference.id
        }
        [PSCustomObject]@{
            id = $entry.id
            type = if ($entry.file) { 'file' } else { 'folder' }
            relativePath = $path
            size = [long]$entry.size
            createdDateTime = $entry.createdDateTime
            lastModifiedDateTime = $entry.lastModifiedDateTime
        }
    })
    $manifest = @($manifest | Sort-Object relativePath)
    ConvertTo-Json -InputObject $manifest -Depth 10 | Set-Content -Encoding UTF8 "$ManifestPath.new"
    Move-Item "$ManifestPath.new" $ManifestPath
    Write-Host "Manifest saved: $ManifestPath" -ForegroundColor Green
}

$paths = @{}
foreach ($entry in $manifest) {
    Assert-MigrationPath $entry.relativePath
    if ($paths.ContainsKey($entry.relativePath)) { throw 'Duplicate destination path.' }
    $paths[$entry.relativePath] = $true
}
$files   = @($manifest | Where-Object { $_.type -eq "file" })
$folders = @($manifest | Where-Object { $_.type -eq "folder" })

$totalBytes = ($files | Measure-Object size -Sum).Sum
$largest = $files | Sort-Object size -Descending | Select-Object -First 1

Write-Host "`n========== INVENTORY ==========" -ForegroundColor Cyan
Write-Host ("Files   : {0:N0}" -f $files.Count)
Write-Host ("Folders : {0:N0}" -f $folders.Count)
Write-Host ("Data    : {0:N2} GiB" -f ($totalBytes / 1GB))

if ($largest) {
    Write-Host ("Largest : {0:N2} GiB  {1}" -f `
        ($largest.size / 1GB), $largest.relativePath)
}

# ------------------------------------------------------------
# Temporary disk check
# ------------------------------------------------------------

if ($Mode -eq 'Inventory') { return }
$tempDrive = ([IO.Path]::GetPathRoot($TempRoot)).TrimEnd("\").TrimEnd(":")
$freeBytes = [IO.DriveInfo]::new($tempDrive).AvailableFreeSpace

Write-Host ("Temp disk free: {0:N2} GiB" -f ($freeBytes / 1GB))

if ($largest -and $freeBytes -lt ($largest.size + 1GB)) {
    throw @"
Not enough temporary disk space.

Largest file : $([Math]::Round($largest.size / 1GB,2)) GB
Free space   : $([Math]::Round($freeBytes / 1GB,2)) GB

The migration uses only ONE temporary file at a time.
Free at least 1 GB more than the largest file before continuing.
"@
}

# ------------------------------------------------------------
# Load verified progress
# ------------------------------------------------------------

$verified = @{}

if (Test-Path $ProgressPath) {
    foreach ($line in Get-Content $ProgressPath) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        try {
            $record = $line | ConvertFrom-Json
            if ($record.status -eq "VERIFIED") {
                $verified[$record.id] = $true
            }
        }
        catch {
            # Ignore an incomplete final JSONL line.
        }
    }
}

# ------------------------------------------------------------
# Create folder hierarchy
# ------------------------------------------------------------

if ($CreateEmptyFolders) {
    Write-Host "`nCreating empty Google Drive folders..." -ForegroundColor Cyan

    $foldersToCreate = @($folders | Sort-Object { $_.relativePath.Length })
    $folderNumber = 0

    foreach ($folder in $foldersToCreate) {
        $folderNumber++
        Write-Host "  Folder $folderNumber/$($foldersToCreate.Count): $($folder.relativePath)"

        try {
            Invoke-Rclone @(
                "mkdir",
                "$GoogleRemote$DestinationRoot/$($folder.relativePath)",
                "--log-level", "ERROR",
                "--contimeout", "30s",
                "--timeout", "2m"
            )
        }
        catch {
            Add-Content -Encoding UTF8 $ErrorLogPath `
                "$(Get-Date -Format o) FOLDER ERROR $($folder.relativePath) :: $($_.Exception.Message)"
            Write-Warning "Could not create folder: $($folder.relativePath)"
        }
    }
}
else {
    Write-Host "`nSkipping empty-folder pre-creation; rclone will create folders as files upload." -ForegroundColor DarkGray
}

# ------------------------------------------------------------
# Determine files for this run
# ------------------------------------------------------------

$pending = @(
    $files | Where-Object { -not $verified.ContainsKey($_.id) }
)

if ($Mode -eq "Pilot") {
    $todo = @($pending | Select-Object -First $PilotCount)
}
else {
    $todo = $pending
}

Write-Host "`n========== MIGRATION ==========" -ForegroundColor Cyan
Write-Host "Mode             : $Mode"
Write-Host "Already verified : $($verified.Count)"
Write-Host "This run         : $($todo.Count)"

if ($todo.Count -eq 0) {
    Write-Host "Nothing to transfer." -ForegroundColor Green
    return
}

# ------------------------------------------------------------
# Resume information
#
# If Ctrl+C happens during a download/upload, current.json tells
# the next run which item the .part file belongs to.
# ------------------------------------------------------------

$currentState = $null

if (Test-Path $CurrentPath) {
    try {
        $currentState = Get-Content -Raw $CurrentPath | ConvertFrom-Json
    }
    catch {
        $currentState = $null
    }
}

# If temp belongs to a different item, discard it.
if (Test-Path $TempFile) {
    if (-not $currentState -or $currentState.id -ne $todo[0].id) {
        Remove-Item -Force $TempFile
    }
}

$index = 0
$failed = 0

    foreach ($item in $todo) {
        $index++

        $current = [PSCustomObject]@{
            id   = $item.id
            path = $item.relativePath
        }

        $current | ConvertTo-Json -Compress |
            Set-Content -Encoding UTF8 $CurrentPath

        Write-Host "`n[$index/$($todo.Count)] $($item.relativePath)" -ForegroundColor Yellow
        Write-Host ("Size: {0:N2} GiB" -f ($item.size / 1GB))

        try {
            # Download / resume.
            $download = Download-GraphFile `
                -ItemId $item.id `
                -Destination $TempFile `
                -ExpectedSize ([Int64]$item.size)

            # Set local Windows creation + modification timestamps.
            $createdUtc =
                ([DateTimeOffset]::Parse($item.createdDateTime)).UtcDateTime

            $modifiedUtc =
                ([DateTimeOffset]::Parse($item.lastModifiedDateTime)).UtcDateTime

            [System.IO.File]::SetCreationTimeUtc($TempFile, $createdUtc)
            [System.IO.File]::SetLastWriteTimeUtc($TempFile, $modifiedUtc)

            $local = Get-Item $TempFile

            if ($local.Length -ne [Int64]$item.size) {
                throw "Local size mismatch immediately before upload."
            }

            if (-not (DatesEqual $local.CreationTimeUtc.ToString("o") `
                                  $item.createdDateTime)) {
                throw "Could not set Windows creation time."
            }

            if (-not (DatesEqual $local.LastWriteTimeUtc.ToString("o") `
                                  $item.lastModifiedDateTime)) {
                throw "Could not set Windows modification time."
            }

            $dest = "$GoogleRemote$DestinationRoot/$($item.relativePath)"

            if (Test-GoogleFile $item $download.Md5) {
                Write-Host 'Existing destination verified.'
            } else {
                Write-Host "Uploading with rclone --metadata..."

                Invoke-Rclone @(
                    "copyto",
                    $TempFile,
                    $dest,
                    "--metadata",
                    "--checksum",
                    "--immutable",
                    # Do not re-upload a multi-gigabyte file repeatedly when
                    # Google Drive fails after receiving it. Stop and let the
                    # next script run verify the remote copy first.
                    "--retries", "1",
                    "--low-level-retries", "1",
                    "--log-level", "INFO",
                    "--contimeout", "30s",
                    "--stats", "10s",
                    "--stats-one-line",
                    "--stats-log-level", "NOTICE"
                )

            }
            # Verify before deleting the local temporary copy.
            Write-Host "Verifying Google Drive metadata..."

            if (-not (Test-GoogleFile $item $download.Md5)) {
                throw "Google Drive verification failed: size/btime/mtime mismatch."
            }

            Write-Host "VERIFIED  MD5=$($download.Md5)" -ForegroundColor Green

            Write-ProgressRecord `
                -Item $item `
                -Status "VERIFIED" `
                -Md5 $download.Md5

            $verified[$item.id] = $true

            # Safe to remove the temporary file only now.
            Remove-Item -Force $TempFile
            Remove-Item -Force -ErrorAction SilentlyContinue $CurrentPath
        }
        catch {
            $failed++

            $message = $_.Exception.Message

            Add-Content -Encoding UTF8 $ErrorLogPath `
                "$(Get-Date -Format o) FILE ERROR $($item.relativePath) :: $message"

            Write-ProgressRecord `
                -Item $item `
                -Status "ERROR" `
                -ErrorMessage $message

            Write-Warning "FAILED: $($item.relativePath)"
            Write-Warning $message
            Write-Warning "Source OneDrive file was NOT modified."
            Write-Warning "Stopping here so the current .part file can be resumed safely."
            Write-Warning "Fix the connection and run the SAME command again."

            # Deliberately stop. This preserves the current partial download
            # and current.json, so the next run resumes this exact item.
            throw
        }
    }
Write-Host "`n========== RUN COMPLETE ==========" -ForegroundColor Cyan
Write-Host "Verified total : $($verified.Count)"
Write-Host "Failed this run: $failed"
Write-Host "Manifest       : $ManifestPath"
Write-Host "Progress       : $ProgressPath"
Write-Host "Errors         : $ErrorLogPath"

if ($failed -gt 0) {
    Write-Warning "Run completed with failures."
    Write-Warning "Run the same command again after the network is stable."
    Write-Warning "Verified files will be skipped."
}
else {
    Write-Host "No failures in this run." -ForegroundColor Green
}

} finally {
    if ($script:HttpClient) { $script:HttpClient.Dispose() }
    if ($script:GraphRedirectClient) { $script:GraphRedirectClient.Dispose() }
    $script:GraphToken = $null
    $lock.Dispose()
}
