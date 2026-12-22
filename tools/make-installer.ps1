# ORT实验室管理系统 安装包构建脚本（Inno Setup 6/7）
#
# 用法：
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\tools\make-installer.ps1
#   -SkipBuild              不重新编译 Release，直接用现有 bin\Release
#   -IsccPath <path>        明确指定 ISCC.exe
#   -OutDir <dir>           安装包输出目录（默认 bin）
#   -SkipSign               不签安装包（默认会用仓库里的 ORT一键报告_TemporaryKey.pfx 签名）
#
# 产物：bin\ORT实验室管理系统_安装包_<完整四段版本>.exe
# 安装向导可选择安装目录 / 是否创建桌面快捷方式 / 数据目录 / 数据库目录；
# 升级时自动读取上次安装的配置。安装包只含程序文件，不含 Data、logs、数据库和凭据。

param(
    [switch]$SkipBuild,
    [string]$OutDir = (Join-Path $PSScriptRoot '..\bin'),
    [string]$IsccPath = '',
    [switch]$SkipSign
)

$ErrorActionPreference = 'Stop'

$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$releaseDir = Join-Path $repoRoot 'bin\Release'
$payloadDir = Join-Path $repoRoot 'bin\installer_payload'
$issPath = Join-Path $repoRoot 'installer\ORT实验室管理系统.iss'
$configHelper = Join-Path $repoRoot 'installer\ort-installer-config.ps1'
$assemblyInfo = Join-Path $repoRoot 'Properties\AssemblyInfo.cs'

function Write-Step($text) { Write-Host "==> $text" -ForegroundColor Cyan }

Write-Step '读取版本号'
$verMatch = Select-String -Path $assemblyInfo -Pattern '^\s*\[assembly:\s*AssemblyVersion\("(\d+\.\d+\.\d+\.\d+)"\)' | Select-Object -First 1
if (-not $verMatch) { throw "无法从 $assemblyInfo 读到 AssemblyVersion" }
$version = $verMatch.Matches[0].Groups[1].Value
$baseName = "ORT实验室管理系统_安装包_$version"
$csproj = Join-Path $repoRoot 'ORT一键报告.csproj'
$csprojVersion = (Select-String -Path $csproj -Pattern '<ApplicationVersion>([^<]+)</ApplicationVersion>' | Select-Object -First 1).Matches[0].Groups[1].Value.Trim()
if ($csprojVersion -ne $version) { throw "csproj 的 ApplicationVersion（$csprojVersion）与 AssemblyInfo（$version）不一致" }
Write-Host "    版本 $version"

if (-not $SkipBuild) {
    $running = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -in @('ORT实验室管理系统', 'SapBridge') }
    if ($running) { throw "请先关闭正在运行的程序（PID: $((@($running.Id) -join ', '))）再构建安装包" }
    $msbuild = $null
    $vswhereCandidates = @(
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'),
        (Join-Path ${env:ProgramFiles} 'Microsoft Visual Studio\Installer\vswhere.exe')
    ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) }
    foreach ($vswhere in $vswhereCandidates) {
        $found = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' 2>$null
        if ($found) { $msbuild = @($found)[0]; break }
    }
    if (-not $msbuild) {
        $cmd = Get-Command MSBuild.exe -ErrorAction SilentlyContinue
        if ($cmd) { $msbuild = $cmd.Source }
    }
    if (-not $msbuild) { throw '未找到 MSBuild.exe，请安装 Visual Studio（含 .NET 桌面开发）或先手工构建 Release 后用 -SkipBuild' }
    Write-Step "重新生成 Release：$msbuild"
    & $msbuild (Join-Path $repoRoot 'ORT一键报告.csproj') `
        /p:Configuration=Release /p:SignManifests=false /p:GenerateManifests=false /v:minimal /nologo /t:Rebuild
    if ($LASTEXITCODE -ne 0) { throw "Release 生成失败（MSBuild 退出码 $LASTEXITCODE）" }
}

Write-Step '检查 Release 产物'
$exeName = 'ORT实验室管理系统.exe'
$required = @($exeName, "$exeName.config", 'NLog.config', 'apply-update.ps1', '更新日志.md', 'SapBridge\SapBridge.exe')
foreach ($relative in $required) {
    if (-not (Test-Path -LiteralPath (Join-Path $releaseDir $relative))) { throw "Release 目录缺少必需文件：$relative" }
}
$exeVersion = [Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $releaseDir $exeName)).FileVersion
if ($exeVersion -ne $version) { throw "Release 的主程序版本（$exeVersion）与 AssemblyInfo（$version）不一致，请重新构建" }
$releaseLog = Join-Path $releaseDir '更新日志.md'
if ((Get-FileHash -LiteralPath (Join-Path $repoRoot '更新日志.md')).Hash -ne (Get-FileHash -LiteralPath $releaseLog).Hash) {
    throw 'Release 目录里的更新日志与仓库根目录不一致，请重新构建 Release'
}

Write-Step '暂存安装包程序文件（排除 Data、logs、pdb、xml）'
if (-not (Test-Path -LiteralPath $issPath)) { throw "找不到安装脚本：$issPath" }
if (-not (Test-Path -LiteralPath $configHelper)) { throw "找不到安装配置脚本：$configHelper" }
if (Test-Path -LiteralPath $payloadDir) { Remove-Item -LiteralPath $payloadDir -Recurse -Force }
New-Item -ItemType Directory -Path $payloadDir -Force | Out-Null
$excludedExtensions = @('.pdb', '.xml')
$excludedDirs = @('Data', 'logs')
$excludedNames = @('.ort-update.lock')
$fileCount = 0
foreach ($file in Get-ChildItem -LiteralPath $releaseDir -File) {
    if ($excludedExtensions -contains $file.Extension.ToLowerInvariant() -or $excludedNames -contains $file.Name -or $file.Name -like '*.tmp') { continue }
    Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $payloadDir $file.Name) -Force
    $fileCount++
}
foreach ($dir in Get-ChildItem -LiteralPath $releaseDir -Directory) {
    if ($excludedDirs -contains $dir.Name -or $dir.Name -like '_pack_*') { continue }
    foreach ($file in Get-ChildItem -LiteralPath $dir.FullName -Recurse -File) {
        if ($excludedExtensions -contains $file.Extension.ToLowerInvariant() -or $file.Name -like '*.tmp') { continue }
        $relative = $file.FullName.Substring($releaseDir.Length + 1)
        $target = Join-Path $payloadDir $relative
        $parent = Split-Path -Parent $target
        if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
        Copy-Item -LiteralPath $file.FullName -Destination $target -Force
        $fileCount++
    }
}
if ($fileCount -lt 20) { throw "暂存的程序文件数量异常（$fileCount）" }
Write-Host "    $fileCount 个文件"

Write-Step '查找 Inno Setup 编译器（ISCC.exe）'
$iscc = $null
$isccCandidates = @()
if ($IsccPath) { $isccCandidates += $IsccPath }
if ($env:INNO_SETUP_ISCC) { $isccCandidates += $env:INNO_SETUP_ISCC }
$isccCmd = Get-Command iscc.exe -ErrorAction SilentlyContinue
if ($isccCmd) { $isccCandidates += $isccCmd.Source }
$isccCandidates += @(
    'C:\Program Files (x86)\Inno Setup 7\ISCC.exe',
    'C:\Program Files\Inno Setup 7\ISCC.exe',
    'C:\Program Files (x86)\Inno Setup 6\ISCC.exe',
    'C:\Program Files\Inno Setup 6\ISCC.exe',
    (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 7\ISCC.exe'),
    (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe'),
    'D:\Scoop\apps\inno-setup\7.1.1\app\ISCC.exe'
)
$isccCandidates += @(Get-ChildItem -Path (Join-Path $env:USERPROFILE 'scoop\apps\inno-setup\*\app\ISCC.exe'), (Join-Path $env:USERPROFILE 'scoop\apps\inno-setup\*\ISCC.exe'), (Join-Path $env:USERPROFILE 'scoop\shims\iscc.exe') -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
foreach ($candidate in $isccCandidates) {
    if ($candidate -and (Test-Path -LiteralPath $candidate)) { $iscc = $candidate; break }
}
if (-not $iscc) { throw '未找到 Inno Setup 编译器 ISCC.exe。请先安装 Inno Setup 6 或 7（https://jrsoftware.org/isinfo.php），或用 -IsccPath 指定 ISCC.exe 的完整路径。' }
Write-Host "    $iscc"

if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
$resolvedOutDir = (Resolve-Path -LiteralPath $OutDir).Path
$expectedInstaller = Join-Path $resolvedOutDir "$baseName.exe"
if (Test-Path -LiteralPath $expectedInstaller) { Remove-Item -LiteralPath $expectedInstaller -Force }

Write-Step "编译安装包"
& $iscc "/DMyAppVersion=$version" "/O$resolvedOutDir" $issPath
if ($LASTEXITCODE -ne 0) { throw "Inno Setup 编译失败（ISCC 退出码 $LASTEXITCODE）" }
if (-not (Test-Path -LiteralPath $expectedInstaller)) { throw "编译结束但未找到安装包：$expectedInstaller" }

# 某些公司防毒会把未签名的 Inno Setup 安装包误判为未知安装器并自动清除；
# 用仓库里的证书签一下名可以让它正常保留（证书是自签名的，目标电脑不验证链也可以运行）。
if (-not $SkipSign) {
    $pfx = Join-Path $repoRoot 'ORT一键报告_TemporaryKey.pfx'
    if (Test-Path -LiteralPath $pfx) {
        $signtool = $null
        $signCmd = Get-Command signtool.exe -ErrorAction SilentlyContinue
        if ($signCmd) { $signtool = $signCmd.Source }
        if (-not $signtool) {
            $kits = 'C:\Program Files (x86)\Windows Kits\10\bin'
            if (Test-Path -LiteralPath $kits) {
                $candidates = @(Get-ChildItem -LiteralPath $kits -Recurse -Filter 'signtool.exe' -ErrorAction SilentlyContinue |
                    Where-Object { $_.FullName -match '\\x64\\signtool\.exe$' } | Sort-Object FullName -Descending | ForEach-Object { $_.FullName })
                if ($candidates.Count -gt 0) { $signtool = $candidates[0] }
            }
        }
        if (-not $signtool) { Write-Host '    警告：未找到 signtool.exe，安装包未签名，可能被防毒软件自动清除。' -ForegroundColor Yellow }
        else {
            Write-Step "签名安装包：$signtool"
            & $signtool sign /fd SHA256 /f $pfx $expectedInstaller | Out-Null
            if ($LASTEXITCODE -ne 0) { throw "安装包签名失败（signtool 退出码 $LASTEXITCODE）" }
        }
    } else {
        Write-Host '    警告：未找到签名证书，安装包未签名，可能被防毒软件自动清除。' -ForegroundColor Yellow
    }
}
if (-not (Test-Path -LiteralPath $expectedInstaller)) { throw "编译后的安装包不存在（可能被杀毒软件清除）：$expectedInstaller" }

$installer = Get-Item -LiteralPath $expectedInstaller
$hash = (Get-FileHash -LiteralPath $installer.FullName -Algorithm SHA256).Hash
Write-Host ''
Write-Host "安装包：$($installer.FullName)" -ForegroundColor Green
Write-Host ("大小：{0:N1} MB；SHA-256：{1}" -f ($installer.Length / 1MB), $hash)
Write-Host "版本：$([Diagnostics.FileVersionInfo]::GetVersionInfo($installer.FullName).FileVersion)"
