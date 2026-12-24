# Isolated integration tests for the PowerShell 5.1 update helper.
param([string]$ReleaseDir = (Join-Path $PSScriptRoot '..\bin\Release'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$repo = Split-Path $PSScriptRoot -Parent
$helper = Join-Path $repo 'tools\apply-update.ps1'
$exeName = (([string][char]0x4f)+[char]0x52+[char]0x54+[char]0x5b9e+[char]0x9a8c+[char]0x5ba4+[char]0x7ba1+[char]0x7406+[char]0x7cfb+[char]0x7edf+'.exe')
$exePath = Join-Path $ReleaseDir $exeName
$version = [Diagnostics.FileVersionInfo]::GetVersionInfo($exePath).FileVersion
$exeBytes = [IO.File]::ReadAllBytes($exePath)
$testRoot = Join-Path $env:TEMP ('ort-updater-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testRoot -Force | Out-Null
$ps = Join-Path $PSHOME 'powershell.exe'
$script:passed = 0

function New-TestPackage([string]$path, [string[]]$extraNames) {
    $zip = [IO.Compression.ZipFile]::Open($path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $entry = $zip.CreateEntry('package/' + $exeName)
        $stream = $entry.Open()
        try { $stream.Write($exeBytes, 0, $exeBytes.Length) } finally { $stream.Dispose() }
        foreach ($name in $extraNames) {
            $entry = $zip.CreateEntry('package/' + $name)
            $stream = $entry.Open()
            $bytes = [Text.Encoding]::UTF8.GetBytes('NEW:' + $name)
            try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
        }
    } finally { $zip.Dispose() }
}

function Invoke-TestUpdate([string]$install, [string]$zip, [int]$expectedExit, [string]$hashOverride, [string]$versionOverride, [string]$preparedDir = '') {
    $hash = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash
    if ($hashOverride) { $hash = $hashOverride }
    $requestedVersion = $version
    if ($versionOverride) { $requestedVersion = $versionOverride }
    $extra = @()
    if ($preparedDir) { $extra += @('-PreparedDir', $preparedDir) }
    & $ps -NoProfile -ExecutionPolicy Bypass -File $helper -ProcessId 2147483647 -ZipPath $zip -InstallDir $install -ExeName $exeName -ExpectedVersion $requestedVersion -ExpectedHash $hash -NoPrompt @extra
    if ($LASTEXITCODE -ne $expectedExit) { throw "Expected exit $expectedExit, got $LASTEXITCODE" }
}

function Assert-Text([string]$path, [string]$text) {
    if ([IO.File]::ReadAllText($path) -ne $text) { throw "Unexpected content: $path" }
}

function New-TestInstall([string]$name) {
    $install = Join-Path $testRoot $name
    New-Item -ItemType Directory -Path $install -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $install $exeName), 'OLD-EXE')
    return $install
}

function Expand-TestPrepared([string]$zip, [string]$target) {
    New-Item -ItemType Directory -Path $target -Force | Out-Null
    $archive = [IO.Compression.ZipFile]::OpenRead($zip)
    try {
        foreach ($entry in $archive.Entries) {
            if ($entry.FullName.EndsWith('/')) { continue }
            $relative = $entry.FullName.Substring('package/'.Length)
            $path = Join-Path $target $relative
            New-Item -ItemType Directory -Path (Split-Path $path -Parent) -Force | Out-Null
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $path, $true)
        }
    } finally { $archive.Dispose() }
}

# Successful recursive installation keeps all user-owned directories and files.
$zip = Join-Path $testRoot 'good.zip'
New-TestPackage $zip @('new.dll','SapBridge/bridge.dll')
$install = New-TestInstall 'success'
foreach ($relative in @('Data/local_settings.json','Data/ort_plans.db','Data/Backups/snapshot.db','Data/OleFiles/file.bin','Data/PlanImages/photo.png','logs/today.log','custom.txt')) {
    $path = Join-Path $install $relative
    New-Item -ItemType Directory -Path (Split-Path $path -Parent) -Force | Out-Null
    [IO.File]::WriteAllText($path, 'USER-DATA')
}
Invoke-TestUpdate $install $zip 0
if ((Get-FileHash (Join-Path $install $exeName)).Hash -ne (Get-FileHash $exePath).Hash) { throw 'Executable copy failed' }
Assert-Text (Join-Path $install 'SapBridge/bridge.dll') 'NEW:SapBridge/bridge.dll'
foreach ($file in Get-ChildItem -LiteralPath $install -File -Recurse | Where-Object { $_.Name -notin @($exeName,'new.dll','bridge.dll','.ort-update.lock') }) {
    Assert-Text $file.FullName 'USER-DATA'
}
$script:passed++; Write-Output 'PASS successful update and user data preservation'

$install = New-TestInstall 'hash'
Invoke-TestUpdate $install $zip 1 ('0' * 64)
Assert-Text (Join-Path $install $exeName) 'OLD-EXE'
$script:passed++; Write-Output 'PASS hash mismatch changes nothing'

$install = New-TestInstall 'version'
Invoke-TestUpdate $install $zip 1 '' '99.0.0.0'
Assert-Text (Join-Path $install $exeName) 'OLD-EXE'
$script:passed++; Write-Output 'PASS executable version mismatch changes nothing'

foreach ($case in @(@('traversal','../escape.dll'), @('data','Data/local_settings.json'))) {
    $badZip = Join-Path $testRoot ($case[0] + '.zip')
    New-TestPackage $badZip @($case[1])
    $install = New-TestInstall $case[0]
    Invoke-TestUpdate $install $badZip 1
    Assert-Text (Join-Path $install $exeName) 'OLD-EXE'
    $script:passed++; Write-Output ('PASS reject ' + $case[0])
}

$badZip = Join-Path $testRoot 'duplicate.zip'
New-TestPackage $badZip @('dup.dll','DUP.dll')
$install = New-TestInstall 'duplicate'
Invoke-TestUpdate $install $badZip 1
Assert-Text (Join-Path $install $exeName) 'OLD-EXE'
$script:passed++; Write-Output 'PASS reject duplicate archive entries'

$install = New-TestInstall 'locked'
$handle = [IO.File]::Open((Join-Path $install $exeName), [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
try { Invoke-TestUpdate $install $zip 1 } finally { $handle.Dispose() }
Assert-Text (Join-Path $install $exeName) 'OLD-EXE'
$script:passed++; Write-Output 'PASS in-use installation changes nothing'

# Fail after the executable has been copied: a file blocks a later target directory.
$install = New-TestInstall 'rollback'
[IO.File]::WriteAllText((Join-Path $install 'SapBridge'), 'USER-BLOCKER')
Invoke-TestUpdate $install $zip 1
Assert-Text (Join-Path $install $exeName) 'OLD-EXE'
Assert-Text (Join-Path $install 'SapBridge') 'USER-BLOCKER'
if (Test-Path -LiteralPath (Join-Path $install 'new.dll')) { throw 'Rollback did not remove a newly installed file' }
$script:passed++; Write-Output 'PASS partial installation rollback'

# The app extracts with progress and passes the prepared folder; the helper validates it and installs directly.
$preparedZip = Join-Path $testRoot 'prepared.zip'
New-TestPackage $preparedZip @('new.dll','SapBridge/bridge.dll')
$preparedDir = Join-Path $testRoot 'prepared-files'
Expand-TestPrepared $preparedZip $preparedDir
$install = New-TestInstall 'prepared'
Invoke-TestUpdate $install $preparedZip 0 '' '' $preparedDir
Assert-Text (Join-Path $install 'new.dll') 'NEW:new.dll'
Assert-Text (Join-Path $install 'SapBridge/bridge.dll') 'NEW:SapBridge/bridge.dll'
$script:passed++; Write-Output 'PASS prepared folder update without re-extracting'

$preparedBad = Join-Path $testRoot 'prepared-bad-files'
New-Item -ItemType Directory -Path $preparedBad -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $preparedDir $exeName) -Destination (Join-Path $preparedBad $exeName)
$install = New-TestInstall 'prepared-missing'
Invoke-TestUpdate $install $preparedZip 1 '' '' $preparedBad
Assert-Text (Join-Path $install $exeName) 'OLD-EXE'
$script:passed++; Write-Output 'PASS prepared folder missing file rejected'
Write-Output "UPDATE_TESTS_PASSED=$script:passed TEST_ROOT=$testRoot"
exit 0
