@echo off
setlocal EnableExtensions
title Erzysh VBA Tools - Installer

set "ERZYSH_CMD_PATH=%~f0"
set "ERZYSH_PAUSE=1"
if /i "%~1"=="--no-pause" set "ERZYSH_PAUSE=0"

powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$code = ((Get-Content -LiteralPath $env:ERZYSH_CMD_PATH -Raw -Encoding UTF8) -split '(?m)^:___POWERSHELL_BELOW___\r?\n', 2)[1]; & ([scriptblock]::Create($code))"
set "EXIT_CODE=%ERRORLEVEL%"

if "%ERZYSH_PAUSE%"=="1" (
    echo %cmdcmdline% | find /i "/c" >nul
    if not errorlevel 1 (
        echo.
        pause
    )
)
exit /b %EXIT_CODE%

:___POWERSHELL_BELOW___
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

Write-Host ''
Write-Host '====================================================' -ForegroundColor Cyan
Write-Host '  Erzysh VBA Tools - GitHub Release Installer' -ForegroundColor Cyan
Write-Host '====================================================' -ForegroundColor Cyan
Write-Host ''

$repoOwner = 'Rilaptra'
$repoName  = 'msword-addins'
$apiUrl    = "https://api.github.com/repos/$repoOwner/$repoName/releases/latest"
$fallbackUrl = "https://github.com/$repoOwner/$repoName/releases/latest/download/ErzyshVBATools.dotm"
$tempDotm  = Join-Path $env:TEMP 'ErzyshVBATools_install.dotm'

$downloadUrl = $null
$releaseTag  = 'latest'

Write-Host '[1/4] Fetching latest release metadata from GitHub...' -ForegroundColor Yellow
try {
    $headers = @{
        'User-Agent' = 'Erzysh-Installer/1.0'
        'Accept'     = 'application/vnd.github.v3+json'
    }
    $release = Invoke-RestMethod -Uri $apiUrl -Headers $headers -TimeoutSec 15
    if ($release.tag_name) {
        $releaseTag = [string]$release.tag_name
    }
    if ($release.assets) {
        $asset = $release.assets | Where-Object { $_.name -eq 'ErzyshVBATools.dotm' } | Select-Object -First 1
        if (-not $asset) {
            $asset = $release.assets | Where-Object { $_.name -like '*.dotm' } | Select-Object -First 1
        }
        if ($asset -and $asset.browser_download_url) {
            $downloadUrl = [string]$asset.browser_download_url
        }
    }
} catch {
    Write-Host "  [WARN] GitHub API lookup failed ($($_.Exception.Message)). Using direct release fallback URL." -ForegroundColor DarkYellow
}

if (-not $downloadUrl) {
    $downloadUrl = $fallbackUrl
}

Write-Host "[2/4] Downloading ErzyshVBATools.dotm ($releaseTag)..." -ForegroundColor Yellow
try {
    if (Test-Path -LiteralPath $tempDotm) {
        Remove-Item -LiteralPath $tempDotm -Force -ErrorAction SilentlyContinue
    }
    Invoke-WebRequest -Uri $downloadUrl -OutFile $tempDotm -Headers @{ 'User-Agent' = 'Erzysh-Installer/1.0' } -UseBasicParsing -TimeoutSec 60
} catch {
    Write-Host "[ERROR] Failed to download ErzyshVBATools.dotm: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host '[3/4] Validating downloaded OpenXML .dotm package...' -ForegroundColor Yellow
if (-not (Test-Path -LiteralPath $tempDotm) -or ((Get-Item -LiteralPath $tempDotm).Length -lt 4)) {
    Write-Host '[ERROR] Downloaded file is missing or empty.' -ForegroundColor Red
    Remove-Item -LiteralPath $tempDotm -Force -ErrorAction SilentlyContinue
    exit 1
}

$fs = [System.IO.File]::OpenRead($tempDotm)
try {
    $b1 = $fs.ReadByte()
    $b2 = $fs.ReadByte()
    if ($b1 -ne 0x50 -or $b2 -ne 0x4B) {
        throw 'File does not start with ZIP/PK signature (0x50 0x4B).'
    }
} finally {
    $fs.Dispose()
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead($tempDotm)
try {
    $entryNames = @($zip.Entries | ForEach-Object { $_.FullName.Replace('\', '/').ToLowerInvariant() })
    $hasVba = $entryNames -contains 'word/vbaproject.bin'
    $hasRibbon = $entryNames -contains 'customui/customui14.xml'
    if (-not $hasVba -or -not $hasRibbon) {
        throw "Invalid .dotm contents (word/vbaProject.bin=$hasVba, customUI/customUI14.xml=$hasRibbon)."
    }
} catch {
    $zip.Dispose()
    Remove-Item -LiteralPath $tempDotm -Force -ErrorAction SilentlyContinue
    Write-Host "[ERROR] Validation failed: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
$zip.Dispose()
Write-Host '  [OK] Validated word/vbaProject.bin and customUI/customUI14.xml.' -ForegroundColor Green

$wordProcs = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
if ($wordProcs.Count -gt 0) {
    Write-Host ''
    Write-Host '[WARN] Microsoft Word (WINWORD.EXE) is currently running.' -ForegroundColor DarkYellow
    $ans = Read-Host 'Close Microsoft Word cleanly now to install the add-in? [Y/n]'
    if ($ans -match '^(n|no)$') {
        Remove-Item -LiteralPath $tempDotm -Force -ErrorAction SilentlyContinue
        Write-Host '[ABORTED] Please close Microsoft Word and run this installer again.' -ForegroundColor Red
        exit 1
    }

    Write-Host '  Closing Microsoft Word cleanly (waiting up to 15s)...' -ForegroundColor Gray
    foreach ($p in $wordProcs) {
        try { $p.CloseMainWindow() | Out-Null } catch {}
    }

    $waited = 0
    while ($waited -lt 30) {
        Start-Sleep -Milliseconds 500
        $waited++
        $remaining = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
        if ($remaining.Count -eq 0) { break }
    }

    $remaining = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
    if ($remaining.Count -gt 0) {
        Write-Host '  [WARN] Word is still running (check for unsaved document prompts).' -ForegroundColor DarkYellow
        $choice = Read-Host 'Press Enter after closing Word manually, type F to force-close, or Q to quit'
        if ($choice -match '^(q|quit)$') {
            Remove-Item -LiteralPath $tempDotm -Force -ErrorAction SilentlyContinue
            Write-Host '[ABORTED] Installation cancelled.' -ForegroundColor Red
            exit 1
        } elseif ($choice -match '^(f|force)$') {
            Stop-Process -Name 'WINWORD' -Force -ErrorAction SilentlyContinue
            Start-Sleep -Milliseconds 500
        }
        if (@(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue).Count -gt 0) {
            Remove-Item -LiteralPath $tempDotm -Force -ErrorAction SilentlyContinue
            Write-Host '[ERROR] WINWORD.EXE is still running. Cannot overwrite locked add-in.' -ForegroundColor Red
            exit 1
        }
    }
    Write-Host '  [OK] Microsoft Word closed.' -ForegroundColor Green
}

Write-Host '[4/4] Installing add-in to Word STARTUP folder...' -ForegroundColor Yellow
$startupDir = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
if (-not (Test-Path -LiteralPath $startupDir)) {
    New-Item -ItemType Directory -Path $startupDir -Force | Out-Null
}

$targetDotm = Join-Path $startupDir 'ErzyshVBATools.dotm'
Copy-Item -LiteralPath $tempDotm -Destination $targetDotm -Force
Unblock-File -LiteralPath $targetDotm -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $tempDotm -Force -ErrorAction SilentlyContinue

$bootReg = 'HKCU:\Software\Microsoft\Office\16.0\Word\Boot'
if (Test-Path -Path $bootReg) {
    Remove-Item -Path $bootReg -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host '  [OK] Cleared Word Fast-Boot cache.' -ForegroundColor Gray
}

Write-Host ''
Write-Host "[SUCCESS] Erzysh VBA Tools ($releaseTag) installed!" -ForegroundColor Green
Write-Host "  Path: $targetDotm" -ForegroundColor Cyan
Write-Host '  You can now open Microsoft Word to use the Erzysh ribbon.' -ForegroundColor White
exit 0
