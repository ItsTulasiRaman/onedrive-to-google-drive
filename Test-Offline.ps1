# Offline integration test. Replace network boundaries in memory only.
$ErrorActionPreference = 'Stop'
$source = Get-Content -Raw (Join-Path $PSScriptRoot 'Migrate.ps1')
$tokens = $errors = $null
$ast = [Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
if ($errors) { throw $errors[0] }
$mocks = @{
    'Read-GraphToken' = ' '
    'Invoke-GraphJson' = {
        param($Uri)
        if ($Uri -like '*delta*') {
            return @{value=@(
                @{id='f';name='a%20b.txt';file=@{mimeType='text/plain'};size=3;parentReference=@{id='d'}
                  createdDateTime='2020-01-01T00:00:00Z'; lastModifiedDateTime='2021-01-01T00:00:00Z'}
                @{id='d';name='Docs';folder=@{childCount=1};parentReference=@{id='root'}}
            );'@odata.deltaLink'='done'}
        }
        return @{id='root'}
    }
    'Download-GraphFile' = {
        param($Destination,$ItemId,$ExpectedSize)
        [IO.File]::WriteAllBytes($Destination,[byte[]](97,98,99))
        return @{Md5=(Get-FileHash $Destination -Algorithm MD5).Hash}
    }
    'Invoke-Rclone' = {
        param($Arguments)
        if ($Arguments[2] -cne 'gdrive:OneDrive Migration/Docs/a%20b.txt') { throw 'Wrong path' }
        $fixture.uploads++
    }
    'Get-RcloneJson' = {
        if ($fixture.uploads) {
            return @{Size=3;Hashes=@{MD5=$fixture.hash};Metadata=@{btime='2020-01-01T00:00:00Z';mtime='2021-01-01T00:00:00Z'}}
        }
    }
}
foreach ($name in $mocks.Keys) {
    $functionNode = $ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name},$true)
    if (!$functionNode) { throw "Missing function $name" }
    $source = $source.Replace($functionNode.Extent.Text, "function $name {`n$($mocks[$name])`n}")
}
$run = [scriptblock]::Create($source)
$fixture = @{uploads=0;hash='bad'}
$previous = $env:LOCALAPPDATA
try {
    $env:LOCALAPPDATA = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
    $options = @{RclonePath='powershell.exe'}
    & $run @options -Mode Inventory
    if ($fixture.uploads) { throw 'Unexpected upload' }
    try { & $run @options -Mode Pilot; throw 'Accepted wrong hash' }
    catch { if ($_ -notmatch 'Destination conflict') { throw } }
    $fixture.hash = '900150983cd24fb0d6963f7d28e17f72'
    & $run @options -Mode Pilot
    & $run @options -Mode Full
    $progress = Get-Content (Join-Path $env:LOCALAPPDATA 'OneDriveToGoogleDrive/job-default/progress.jsonl')
    if ($fixture.uploads -ne 1 -or @($progress -match 'VERIFIED').Count -ne 1) { throw 'Resume failed' }
    try { & $run @options -DestinationRoot Other; throw 'Accepted changed destination' }
    catch { if ($_ -notmatch 'Source or destination changed') { throw } }
    Write-Host 'Offline checks passed'
} finally {
    $env:LOCALAPPDATA = $previous
}
