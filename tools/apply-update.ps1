param(
    [Parameter(Mandatory=$true)][int]$ProcessId,
    [Parameter(Mandatory=$true)][string]$ZipPath,
    [Parameter(Mandatory=$true)][string]$InstallDir,
    [Parameter(Mandatory=$true)][string]$ExeName,
    [Parameter(Mandatory=$true)][string]$ExpectedVersion,
    [Parameter(Mandatory=$true)][string]$ExpectedHash,
    [string]$PreparedDir = '',
    [switch]$NoPrompt
)

# ASCII source keeps this helper compatible with Windows PowerShell 5.1.
$ErrorActionPreference = 'Stop'
$install = [IO.Path]::GetFullPath($InstallDir).TrimEnd([char]92)
$temp = Join-Path $env:TEMP ('ort_update_' + [guid]::NewGuid().ToString('N'))
$stage = Join-Path $temp 'stage'
$backup = Join-Path $temp 'backup'
$logPath = Join-Path $temp 'update.log'
$changed = [Collections.Generic.List[string]]::new()
$fileList = [Collections.Generic.List[string]]::new()
$lock = $null
$rollbackFailed = $false
$exitCode = 0
$targetHandles = @{}

function Test-ProgramFile([string]$relative) {
    $parts = $relative -split '[\\/]'
    if ($parts.Count -gt 1) {
        return $parts[0] -in @('Templates','SapBridge','x64','x86','en','zh-CN','zh-TW','runtimes') -and
            $relative -notmatch '(?i)\.(db|sqlite|pfx|log)(-|$)' -and $relative -notmatch '(?i)(^|[\\/])(Data|logs|Backups)([\\/]|$)'
    }
    return $relative -match '(?i)\.(exe|dll)$|\.exe\.config$' -or $relative -in @('NLog.config','apply-update.ps1') -or
        $relative -eq (([string][char]0x66f4)+[char]0x65b0+[char]0x65e5+[char]0x5fd7+'.md')
}

function Assert-NoReparsePoint([string]$path) {
    $cursor = $path
    while ($cursor -and $cursor.Length -ge $install.Length) {
        if (Test-Path -LiteralPath $cursor) {
            if ((Get-Item -LiteralPath $cursor -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) {
                throw "Update target contains a reparse point: $cursor"
            }
        }
        if ($cursor -eq $install) { break }
        $cursor = Split-Path -Parent $cursor
    }
}

try {
    if (-not (Test-Path -LiteralPath $install -PathType Container)) { throw 'Installation folder does not exist.' }
    if ($ExeName -ne [IO.Path]::GetFileName($ExeName)) { throw 'Invalid executable name.' }
    $driveInfo = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($install))
    if ($install.StartsWith('\\') -or $driveInfo.DriveType -eq [IO.DriveType]::Network) {
        throw 'Automatic update is limited to a local installation; shared program folders are not modified.'
    }
    Assert-NoReparsePoint $install
    if ($PreparedDir) {
        $PreparedDir = [IO.Path]::GetFullPath($PreparedDir).TrimEnd([char]92)
        if (-not (Test-Path -LiteralPath $PreparedDir -PathType Container)) { throw 'Prepared update folder does not exist.' }
        $stage = $PreparedDir
    } else {
        New-Item -ItemType Directory -Path $stage -Force | Out-Null
    }
    New-Item -ItemType Directory -Path $backup -Force | Out-Null
    if ((Get-FileHash -LiteralPath $ZipPath -Algorithm SHA256).Hash -ne $ExpectedHash) { throw 'Update archive hash mismatch.' }

    # Prepare everything before waiting for the old process or touching installed files.
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($ZipPath)
    try {
        $root = $null
        $total = [long]0
        $seen = @{}
        if ($zip.Entries.Count -gt 20000) { throw 'Too many archive entries.' }
        foreach ($entry in $zip.Entries) {
            $name = $entry.FullName.Replace('/', '\')
            $parts = $name -split '\\'
            if ($name -match '^\\|:|(^|\\)\.\.?($|\\)' -or $parts.Count -lt 2) { throw "Invalid archive path: $name" }
            if ($null -eq $root) { $root = $parts[0] }
            if ($parts[0] -ne $root) { throw 'Archive must contain exactly one top-level folder.' }
            if ($name.EndsWith('\')) { continue }
            $relative = $name.Substring($root.Length + 1)
            if (-not (Test-ProgramFile $relative)) { throw "Unexpected program file: $relative" }
            if ($seen.ContainsKey($relative)) { throw "Duplicate archive entry: $relative" }
            $seen[$relative] = $true
            $dest = [IO.Path]::GetFullPath((Join-Path $stage $relative))
            if (-not $dest.StartsWith($stage + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Archive escapes staging folder.' }
            $total += $entry.Length
            if ($total -gt 2GB) { throw 'Update archive exceeds size limit.' }
            if ($PreparedDir) {
                # The app already extracted the archive with progress and passed the prepared folder.
                # The zip is still validated above; verify each prepared file matches its entry before use.
                if (-not (Test-Path -LiteralPath $dest -PathType Leaf)) { throw "Prepared update file is missing: $relative" }
                if ((Get-Item -LiteralPath $dest -Force).Length -ne [long]$entry.Length) { throw "Prepared update file size mismatch: $relative" }
            } else {
                New-Item -ItemType Directory -Path (Split-Path -Parent $dest) -Force | Out-Null
                $inputStream = $entry.Open()
                try {
                    $outputStream = [IO.File]::Create($dest)
                    try { $inputStream.CopyTo($outputStream) } finally { $outputStream.Dispose() }
                } finally { $inputStream.Dispose() }
            }
            $fileList.Add($relative)
        }
    } finally { $zip.Dispose() }
    $exeSource = Join-Path $stage $ExeName
    if (-not (Test-Path -LiteralPath $exeSource)) { throw 'Executable is missing from archive.' }
    if ([Diagnostics.FileVersionInfo]::GetVersionInfo($exeSource).FileVersion -ne $ExpectedVersion) { throw 'Executable version mismatch.' }

    $proc = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($proc -and -not $proc.WaitForExit(120000)) { throw 'Old application is still running. No files were changed.' }
    # Share-wide lock also protects an installation used from multiple computers.
    $lockPath = Join-Path $install '.ort-update.lock'
    $lock = [IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)

    foreach ($relative in $fileList) {
        $target = Join-Path $install $relative
        Assert-NoReparsePoint $target
        if (Test-Path -LiteralPath $target) {
            # Detect other running clients and read-only targets before any replacement.
            $handle = [IO.File]::Open($target, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
            $targetHandles[$relative] = $handle
            $saved = Join-Path $backup $relative
            New-Item -ItemType Directory -Path (Split-Path -Parent $saved) -Force | Out-Null
            $saveStream = [IO.File]::Create($saved)
            try { $handle.CopyTo($saveStream) } finally { $saveStream.Dispose() }
            $handle.Position = 0
        }
    }
    foreach ($relative in $fileList) {
        $target = Join-Path $install $relative
        New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null
        $changed.Add($relative)
        if (-not $targetHandles.ContainsKey($relative)) {
            $targetHandles[$relative] = [IO.File]::Open($target, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        }
        $outputStream = $targetHandles[$relative]
        $inputStream = [IO.File]::OpenRead((Join-Path $stage $relative))
        try {
            $outputStream.Position = 0
            $inputStream.CopyTo($outputStream)
            $outputStream.SetLength($inputStream.Length)
            $outputStream.Flush($true)
        } finally { $inputStream.Dispose() }
    }
} catch {
    $exitCode = 1
    $failure = $_.Exception.Message
    for ($i = $changed.Count - 1; $i -ge 0; $i--) {
        $relative = $changed[$i]
        $target = Join-Path $install $relative
        $saved = Join-Path $backup $relative
        try {
            if (Test-Path -LiteralPath $saved) {
                $restore = [IO.File]::OpenRead($saved)
                $outputStream = $targetHandles[$relative]
                try {
                    $outputStream.Position = 0
                    $restore.CopyTo($outputStream)
                    $outputStream.SetLength($restore.Length)
                    $outputStream.Flush($true)
                } finally { $restore.Dispose() }
            } elseif (Test-Path -LiteralPath $target) {
                if ($targetHandles.ContainsKey($relative)) {
                    $targetHandles[$relative].Dispose()
                    $targetHandles.Remove($relative)
                }
                Remove-Item -LiteralPath $target -Force
            }
        } catch { $rollbackFailed = $true; $failure += "`nRollback failed for $relative : $($_.Exception.Message)" }
    }
    New-Item -ItemType Directory -Path $temp -Force | Out-Null
    $failure | Set-Content -LiteralPath $logPath -Encoding UTF8
    Write-Output "UPDATE_FAILED: $failure; RECOVERY_FILES=$temp"
} finally {
    foreach ($handle in $targetHandles.Values) { $handle.Dispose() }
    if ($lock) {
        $lock.Dispose()
        Remove-Item -LiteralPath $lockPath -Force -ErrorAction SilentlyContinue
    }
}

if (-not $NoPrompt) {
    Add-Type -AssemblyName PresentationFramework
    if ($exitCode -eq 0) {
        $restart = [Windows.MessageBox]::Show("Update completed ($ExpectedVersion). Restart ORT now?", 'ORT Update', 'YesNo', 'Information')
        if ($restart -eq [Windows.MessageBoxResult]::Yes) {
            Start-Process -FilePath (Join-Path $install $ExeName) -WorkingDirectory $install
        }
    } else {
        [Windows.MessageBox]::Show("Update failed. Recovery files and log: $temp`n$failure", 'ORT Update', 'OK', 'Error') | Out-Null
        if (-not $rollbackFailed -and -not (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) {
            try { Start-Process -FilePath (Join-Path $install $ExeName) -WorkingDirectory $install } catch { }
        }
    }
}
if ($exitCode -eq 0) {
    Write-Output "UPDATE_OK: $ExpectedVersion"
    # Only delete this helper's verified, unique staging directory after success.
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}
# Clean only the unique download directory owned by the application.
$downloadParent = Split-Path -Parent ([IO.Path]::GetFullPath($ZipPath))
$downloadRoot = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) (([string][char]0x4f)+'RT'+[char]0x5b9e+[char]0x9a8c+[char]0x5ba4+[char]0x7ba1+[char]0x7406+[char]0x7cfb+[char]0x7edf+'\update')
if ((Split-Path -Parent $downloadParent) -eq $downloadRoot -and (Split-Path -Leaf $downloadParent) -match '^[0-9a-f]{32}$') {
    Remove-Item -LiteralPath $downloadParent -Recurse -Force -ErrorAction SilentlyContinue
}
exit $exitCode
