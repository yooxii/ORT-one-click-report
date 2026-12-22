# ORT installer configuration helper (Windows PowerShell 5.1).
# - Validates the data/database folders chosen in the installer.
# - Updates DataFolder / DatabaseFolder in <install>\Data\local_settings.json.
#   Existing settings (SAP connection, layouts, reminders, etc.) are preserved.
# - Records the effective settings for the next installer run (upgrade prefill).
param(
    [string]$DataFolder = '',
    [string]$DatabaseFolder = '',
    [string]$SettingsPath,
    [string]$SourceSettingsPath,
    [string]$InstallDir,
    [string]$Version,
    [string]$DesktopShortcut = '1',
    [switch]$ValidateOnly,
    [switch]$PrefillOnly,
    [string]$PrefillFromSettings,
    [string]$ErrorLog
)

$ErrorActionPreference = 'Stop'
trap {
    $detail = ($_ | Out-String)
    try {
        if (-not [string]::IsNullOrWhiteSpace($ErrorLog)) {
            $logDir = Split-Path -Parent $ErrorLog
            if ($logDir -and -not [IO.Directory]::Exists($logDir)) { [IO.Directory]::CreateDirectory($logDir) | Out-Null }
            [IO.File]::WriteAllText($ErrorLog, $detail, (New-Object System.Text.UTF8Encoding($false)))
        }
    } catch { }
    Write-Error $detail
    exit 1
}
$regKey = 'HKCU:\Software\ORT实验室管理系统\Installer'

if ($PrefillOnly) {
    # 升级时由安装向导调用：把上次安装的 local_settings.json 里的数据目录/数据库目录读进注册表，
    # 让 Inno Setup 用 RegQueryStringValue 直接预填输入框（避免脚本解析 UTF-8 JSON 的编码问题）。
    if ([string]::IsNullOrWhiteSpace($PrefillFromSettings) -or -not [IO.File]::Exists($PrefillFromSettings)) { exit 0 }
    try {
        $prev = [IO.File]::ReadAllText($PrefillFromSettings, [Text.Encoding]::UTF8) | ConvertFrom-Json
        $prevData = if ($prev.PSObject.Properties['DataFolder']) { [string]$prev.DataFolder } else { '' }
        $prevDb = if ($prev.PSObject.Properties['DatabaseFolder']) { [string]$prev.DatabaseFolder } else { '' }
        if ([string]::IsNullOrWhiteSpace($prevData) -and [string]::IsNullOrWhiteSpace($prevDb)) { exit 0 }
        if ([string]::IsNullOrWhiteSpace($prevDb)) { $prevDb = $prevData }
        if (-not (Test-Path -Path $regKey)) { New-Item -Path $regKey -Force | Out-Null }
        if (-not [string]::IsNullOrWhiteSpace($prevData)) { Set-ItemProperty -Path $regKey -Name 'DataFolder' -Value $prevData }
        if (-not [string]::IsNullOrWhiteSpace($prevDb)) { Set-ItemProperty -Path $regKey -Name 'DatabaseFolder' -Value $prevDb }
    } catch {
        # 读不到旧配置时安装向导沿用注册表/默认值，不阻塞安装。
    }
    exit 0
}

function Normalize-Folder([string]$value, [string]$label) {
    $text = if ($null -eq $value) { '' } else { $value.Trim() }
    $text = $text.Trim('"').Trim()
    $text = [Environment]::ExpandEnvironmentVariables($text)
    if ([string]::IsNullOrWhiteSpace($text)) { throw "$label 不能为空。" }
    $text = $text.Replace('/', '\')
    if (-not [IO.Path]::IsPathRooted($text)) {
        throw "$label 必须是完整路径，例如 D:\ORT数据 或 \\服务器\共享\目录。当前值：$value"
    }
    try { $full = [IO.Path]::GetFullPath($text) }
    catch { throw "$label 路径无效：$value（$($_.Exception.Message)）" }
    if ($full.Length -gt 3) { $full = $full.TrimEnd('\') }
    return $full
}

function Ensure-WritableFolder([string]$path, [string]$label) {
    try {
        if (-not [IO.Directory]::Exists($path)) {
            [IO.Directory]::CreateDirectory($path) | Out-Null
        }
        $probe = Join-Path $path ('.ort-install-probe-' + [guid]::NewGuid().ToString('N') + '.tmp')
        [IO.File]::WriteAllText($probe, 'ORT')
        [IO.File]::Delete($probe)
    } catch {
        throw "$label 不可用：$($_.Exception.Message)`r`n路径：$path"
    }
}

function Set-JsonProperty($object, [string]$name, $value) {
    if ($null -eq $object) { throw '没有可写入的设置对象。' }
    if ($null -ne $object.PSObject.Properties[$name]) {
        $object.$name = $value
    } else {
        $object | Add-Member -NotePropertyName $name -NotePropertyValue $value -Force
    }
}

$data = Normalize-Folder $DataFolder '数据目录'
$database = Normalize-Folder $DatabaseFolder '数据库目录'
Ensure-WritableFolder $data '数据目录'
$sameFolder = [string]::Equals($data, $database, [StringComparison]::OrdinalIgnoreCase)
if (-not $sameFolder) { Ensure-WritableFolder $database '数据库目录' }
if ($ValidateOnly) {
    Write-Output 'VALID'
    exit 0
}

if ([string]::IsNullOrWhiteSpace($SettingsPath)) { throw '缺少设置文件路径（SettingsPath）。' }
if ([string]::IsNullOrWhiteSpace($InstallDir)) { throw '缺少安装目录（InstallDir）。' }

$settings = $null
foreach ($candidate in @($SettingsPath, $SourceSettingsPath)) {
    if ([string]::IsNullOrWhiteSpace($candidate)) { continue }
    if (-not [IO.File]::Exists($candidate)) { continue }
    try {
        $jsonText = [IO.File]::ReadAllText($candidate, [Text.Encoding]::UTF8)
        $settings = $jsonText | ConvertFrom-Json
    } catch {
        throw "读取原有设置失败：$candidate`r`n$($_.Exception.Message)"
    }
    if ($null -eq $settings) { $settings = New-Object PSObject }
    break
}
if ($null -eq $settings) { $settings = New-Object PSObject }

Set-JsonProperty $settings 'DataFolder' $data
# 同一目录时不单独写 DatabaseFolder，保持旧版“跟随数据目录”的行为（以后在程序里改数据目录仍会一起迁移）。
if ($sameFolder) { Set-JsonProperty $settings 'DatabaseFolder' $null }
else { Set-JsonProperty $settings 'DatabaseFolder' $database }

$parent = Split-Path -Parent $SettingsPath
if (-not [IO.Directory]::Exists($parent)) { [IO.Directory]::CreateDirectory($parent) | Out-Null }
$newJson = $settings | ConvertTo-Json -Depth 20
$tempPath = $SettingsPath + '.tmp-' + [guid]::NewGuid().ToString('N')
try {
    [IO.File]::WriteAllText($tempPath, $newJson, (New-Object System.Text.UTF8Encoding($false)))
    if ([IO.File]::Exists($SettingsPath)) {
        # Keep a copy of the original local settings on upgrades and use a non-null backup path
        # (Windows PowerShell 5.1 can bind a $null backup path to an empty/invalid path).
        $backupPath = $SettingsPath + '.before-install.bak'
        [IO.File]::Replace($tempPath, $SettingsPath, $backupPath, $true)
    } else {
        [IO.File]::Move($tempPath, $SettingsPath)
    }
} finally {
    if ([IO.File]::Exists($tempPath)) { [IO.File]::Delete($tempPath) }
}

# 记录本次安装的选择，下次运行安装程序（升级）时自动读取并预填。
$install = Normalize-Folder $InstallDir '安装目录'
try {
    if (-not (Test-Path -Path $regKey)) { New-Item -Path $regKey -Force | Out-Null }
    Set-ItemProperty -Path $regKey -Name 'InstallDir' -Value $install
    Set-ItemProperty -Path $regKey -Name 'DataFolder' -Value $data
    Set-ItemProperty -Path $regKey -Name 'DatabaseFolder' -Value $(if ($sameFolder) { $data } else { $database })
    Set-ItemProperty -Path $regKey -Name 'DesktopShortcut' -Value $(if ($DesktopShortcut -eq '1') { '1' } else { '0' })
    if (-not [string]::IsNullOrWhiteSpace($Version)) { Set-ItemProperty -Path $regKey -Name 'Version' -Value $Version }
    Set-ItemProperty -Path $regKey -Name 'LastInstall' -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
} catch {
    throw "保存安装配置记录失败：$($_.Exception.Message)"
}

Write-Output ('CONFIG_OK data=' + $data + ' database=' + $(if ($sameFolder) { $data } else { $database }))
if (-not [string]::IsNullOrWhiteSpace($ErrorLog) -and [IO.File]::Exists($ErrorLog)) { [IO.File]::Delete($ErrorLog) }
exit 0
