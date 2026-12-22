param(
    [Parameter(Mandatory=$true)][int]$ProcessId,
    [Parameter(Mandatory=$true)][string]$ZipPath,
    [Parameter(Mandatory=$true)][string]$InstallDir,
    [Parameter(Mandatory=$true)][string]$ExeName,
    [Parameter(Mandatory=$true)][string]$ExpectedVersion
)

$ErrorActionPreference = 'Stop'
$install = [System.IO.Path]::GetFullPath($InstallDir)
$temp = Join-Path $env:TEMP ('ort_update_' + [guid]::NewGuid().ToString('N'))
$extract = Join-Path $temp 'package'
$logPath = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'ORT实验室管理系统\update\last-update-error.log'
$backup = Join-Path $temp 'backup'
New-Item -ItemType Directory -Path $extract -Force | Out-Null
New-Item -ItemType Directory -Path $backup -Force | Out-Null
$changed = [System.Collections.Generic.List[string]]::new()

try {
    $proc = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($proc) { $proc.WaitForExit() }

    Expand-Archive -LiteralPath $ZipPath -DestinationPath $extract -Force
    $roots = @(Get-ChildItem -LiteralPath $extract -Force)
    if ($roots.Count -eq 1 -and $roots[0].PSIsContainer) { $source = $roots[0].FullName } else { $source = $extract }
    $exeSource = Join-Path $source $ExeName
    if (-not (Test-Path -LiteralPath $exeSource)) { throw "更新包中找不到 $ExeName" }
    $actualVersion = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($exeSource).FileVersion
    if ($actualVersion -ne $ExpectedVersion) { throw "更新包程序版本与清单不符：$actualVersion / $ExpectedVersion" }

    $stage = Join-Path $temp 'stage'
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    foreach ($file in Get-ChildItem -LiteralPath $source -File -Recurse -Force) {
        $relative = $file.FullName.Substring($source.Length).TrimStart('\','/')
        $parts = $relative -split '[\\/]'
        if ($parts.Count -eq 0 -or $parts[0] -in @('Data','logs') -or $relative -match '(^|[\\/])\.\.([\\/]|$)') { continue }
        $dest = [System.IO.Path]::GetFullPath((Join-Path $stage $relative))
        if (-not $dest.StartsWith($stage.TrimEnd('\') + '\', [System.StringComparison]::OrdinalIgnoreCase)) { throw "更新包含非法路径：$relative" }
        $parent = Split-Path -Parent $dest
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
        Copy-Item -LiteralPath $file.FullName -Destination $dest -Force
    }

    foreach ($file in Get-ChildItem -LiteralPath $stage -File -Recurse -Force) {
        $relative = $file.FullName.Substring($stage.Length).TrimStart('\','/')
        if ($relative -match '(^|[\\/])Data([\\/]|$)|(^|[\\/])logs([\\/]|$)') { continue }
        $target = Join-Path $install $relative
        $targetParent = Split-Path -Parent $target
        New-Item -ItemType Directory -Path $targetParent -Force | Out-Null
        if (Test-Path -LiteralPath $target) {
            $saved = Join-Path $backup $relative
            New-Item -ItemType Directory -Path (Split-Path -Parent $saved) -Force | Out-Null
            Copy-Item -LiteralPath $target -Destination $saved -Force
        }
        $changed.Add($relative)
        Copy-Item -LiteralPath $file.FullName -Destination $target -Force
    }

    Add-Type -AssemblyName PresentationFramework
    $restart = [System.Windows.MessageBox]::Show(
        "更新已完成，当前版本为 $ExpectedVersion。`n`n是否立即重新启动 ORT 实验室管理系统？",
        'ORT 自动更新', 'YesNo', 'Information')
    if ($restart -eq [System.Windows.MessageBoxResult]::Yes) {
        Start-Process -FilePath (Join-Path $install $ExeName) -WorkingDirectory $install
    }
} catch {
    $failure = $_.Exception.Message
    foreach ($relative in @($changed | Select-Object -Reverse)) {
        $target = Join-Path $install $relative
        $saved = Join-Path $backup $relative
        try {
            if (Test-Path -LiteralPath $saved) { Copy-Item -LiteralPath $saved -Destination $target -Force }
            elseif (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }
        } catch { $failure += "`n回滚 $relative 失败：$($_.Exception.Message)" }
    }
    $logParent = Split-Path -Parent $logPath
    New-Item -ItemType Directory -Path $logParent -Force | Out-Null
    $failure | Set-Content -LiteralPath $logPath -Encoding UTF8
    try { Start-Process -FilePath (Join-Path $install $ExeName) -WorkingDirectory $install } catch { }
    Add-Type -AssemblyName PresentationFramework
    [System.Windows.MessageBox]::Show("自动更新失败，已尝试恢复旧文件：`n$failure`n`n详细记录：$logPath", 'ORT 自动更新', 'OK', 'Error') | Out-Null
} finally {
    try { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue } catch { }
}
