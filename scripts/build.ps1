# ==============================================================================
#  ERZYSH VBA TOOLS - AUTOMATED BUILD PIPELINE
#  Compiles VBA source modules (.bas) and Fluent Ribbon XML into ErzyshVBATools.dotm
# ==============================================================================

param(
    [switch]$InstallToStartup = $false
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$scriptDir = $PSScriptRoot
if (-not $scriptDir) { $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path }
$rootDir = (Resolve-Path (Join-Path $scriptDir "..")).Path
$srcVbaDir = [System.IO.Path]::GetFullPath((Join-Path $rootDir "src\vba"))
$ribbonXmlPath = [System.IO.Path]::GetFullPath((Join-Path $rootDir "src\ribbon\customUI14.xml"))
$distDir = [System.IO.Path]::GetFullPath((Join-Path $rootDir "dist"))
$distDotm = [System.IO.Path]::GetFullPath((Join-Path $distDir "ErzyshVBATools.dotm"))

$regSysPath = "HKCU:\Software\VB and VBA Program Settings\ErzyshVBA\System"
if (-not (Test-Path $regSysPath)) {
    New-Item -Path $regSysPath -Force | Out-Null
}
Set-ItemProperty -Path $regSysPath -Name "RepoPath" -Value $rootDir

Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "       ERZYSH VBA TOOLS - BUILD PIPELINE            " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "Source VBA Directory : $srcVbaDir"
Write-Host "Ribbon XML Path      : $ribbonXmlPath"
Write-Host "Target DOTM Output   : $distDotm"

if (-not (Test-Path $srcVbaDir)) {
    Write-Error "Source VBA directory not found: $srcVbaDir"
    exit 1
}

$packageJsonPath = Join-Path $rootDir "package.json"
if (-not (Test-Path $packageJsonPath)) {
    Write-Error "package.json not found: $packageJsonPath"
    exit 1
}
$pkgVersion = (Get-Content -LiteralPath $packageJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json).version
if ([string]::IsNullOrWhiteSpace($pkgVersion)) {
    Write-Error "Missing 'version' field in $packageJsonPath"
    exit 1
}

$modCorePath = Join-Path $srcVbaDir "modCore.bas"
if (-not (Test-Path $modCorePath)) {
    Write-Error "modCore.bas not found: $modCorePath"
    exit 1
}
$modCoreContent = [System.IO.File]::ReadAllText($modCorePath, [System.Text.Encoding]::UTF8)
$versionRegex = '(?m)(Public Const ERZYSH_VERSION As String = ")([^"]+)(")'
$versionMatch = [regex]::Match($modCoreContent, $versionRegex)
if (-not $versionMatch.Success) {
    Write-Error "Could not find ERZYSH_VERSION constant in $modCorePath"
    exit 1
}
if ($versionMatch.Groups[2].Value -ne $pkgVersion) {
    $updatedModCore = [regex]::Replace($modCoreContent, $versionRegex, "`${1}$pkgVersion`${3}", 1)
    [System.IO.File]::WriteAllText($modCorePath, $updatedModCore, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Synced ERZYSH_VERSION in modCore.bas: $($versionMatch.Groups[2].Value) -> $pkgVersion" -ForegroundColor Cyan
} else {
    Write-Host "ERZYSH_VERSION in modCore.bas already matches package.json ($pkgVersion)" -ForegroundColor DarkGray
}

if (-not (Test-Path $ribbonXmlPath)) {
    Write-Error "Ribbon XML file not found: $ribbonXmlPath"
    exit 1
}

if (-not (Test-Path $distDir)) {
    New-Item -ItemType Directory -Path $distDir -Force | Out-Null
}

if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Word.Application')) {
    Write-Error "Microsoft Word COM class 'Word.Application' is not registered (80040154 / REGDB_E_CLASSNOTREG). Microsoft Word must be installed on Windows to compile VBA modules into .dotm."
    exit 1
}

# Check if existing build artifact is locked before removing
if (Test-Path $distDotm) {
    try {
        $lockStream = [System.IO.File]::Open($distDotm, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $lockStream.Close()
        $lockStream.Dispose()
    }
    catch {
        Write-Error "Target artifact '$distDotm' is locked by another process (e.g., Microsoft Word). Close the file or Word and retry."
        exit 1
    }
    Remove-Item -Path $distDotm -Force
}

$startTime = [System.DateTime]::Now

$word = $null
$doc = $null
$docVerify = $null

try {
    Write-Host "`n[STEP 1/3] Compiling VBA modules via Microsoft Word COM..." -ForegroundColor Yellow

    try {
        $word = New-Object -ComObject Word.Application
    }
    catch {
        $msg = $_.Exception.Message
        $innerMsg = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { "" }
        if ($msg -match '80040154|REGDB_E_CLASSNOTREG|Class not registered' -or $innerMsg -match '80040154|REGDB_E_CLASSNOTREG|Class not registered') {
            throw "Failed to instantiate Word.Application COM object (80040154 / REGDB_E_CLASSNOTREG). Microsoft Word is required for COM compilation; on CI runners without Word, run 'bun scripts/verify.ts' to validate the pre-built dist/ErzyshVBATools.dotm."
        }
        throw
    }
    $word.Visible = $false
    $word.DisplayAlerts = 0 # wdAlertsNone
    $word.ScreenUpdating = $false
    $word.Options.CheckSpellingAsYouType = $false
    $word.Options.CheckGrammarAsYouType = $false

    # Unload any already-loaded Erzysh add-in in this COM session so BakeHotkeysForBuild runs on the new template
    foreach ($ai in @($word.AddIns)) {
        if ($ai.Name -like "*Erzysh*") { $ai.Installed = $false }
    }

    # 1. Create a fresh document and save as .dotm template
    $doc = $word.Documents.Add()
    # 15 = wdFormatXMLTemplateMacroEnabled (.dotm)
    $doc.SaveAs2($distDotm, 15)

    # 2. Import all .bas files from src/vba/
    $basFiles = Get-ChildItem -Path $srcVbaDir -Filter "*.bas" | Sort-Object Name
    Write-Host "Found $($basFiles.Count) VBA modules to import:"

    foreach ($file in $basFiles) {
        Write-Host "  -> Importing: $($file.Name)" -ForegroundColor DarkGray
        $doc.VBProject.VBComponents.Import($file.FullName) | Out-Null
    }

    Write-Host "  -> Baking default hotkeys into template..." -ForegroundColor DarkGray
    $word.Run("modHotkeys.BakeHotkeysForBuild") | Out-Null
    $doc.Saved = $false
    $doc.Save()
    $doc.Close(0)
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null
    $doc = $null
    Write-Host "[OK] All VBA modules successfully imported and compiled." -ForegroundColor Green

    Write-Host "`n[STEP 2/3] Injecting Fluent Ribbon XML (customUI14.xml)..." -ForegroundColor Yellow

    $ribbonXmlContent = [System.IO.File]::ReadAllText($ribbonXmlPath, [System.Text.Encoding]::UTF8)

    $zip = [System.IO.Compression.ZipFile]::Open($distDotm, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        # 1. Add/Update customUI/customUI14.xml
        $entry = $zip.GetEntry("customUI/customUI14.xml")
        if ($entry) { $entry.Delete() }
        $entry = $zip.CreateEntry("customUI/customUI14.xml", [System.IO.Compression.CompressionLevel]::Optimal)
        $writer = New-Object System.IO.StreamWriter($entry.Open(), [System.Text.Encoding]::UTF8)
        try {
            $writer.Write($ribbonXmlContent)
        }
        finally {
            $writer.Dispose()
        }

        # 2. Update _rels/.rels to link customUI
        $relsEntry = $zip.GetEntry("_rels/.rels")
        if ($relsEntry) {
            $reader = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
            try {
                $relsContent = $reader.ReadToEnd()
            }
            finally {
                $reader.Dispose()
            }

            if ($relsContent -notmatch "customUI/customUI14.xml") {
                $newRel = '<Relationship Id="rIdCustomUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
                $relsContent = $relsContent -replace '</Relationships>', "$newRel</Relationships>"

                $relsEntry.Delete()
                $newRelsEntry = $zip.CreateEntry("_rels/.rels", [System.IO.Compression.CompressionLevel]::Optimal)
                $relsWriter = New-Object System.IO.StreamWriter($newRelsEntry.Open(), [System.Text.Encoding]::UTF8)
                try {
                    $relsWriter.Write($relsContent)
                }
                finally {
                    $relsWriter.Dispose()
                }
            }
        }
        Write-Host "[OK] Fluent Ribbon XML injected successfully into OpenXML package." -ForegroundColor Green
    }
    finally {
        $zip.Dispose()
    }

    Write-Host "`n[STEP 3/3] Verifying build integrity..." -ForegroundColor Yellow

    # Reuse the same headless $word COM instance (saves a full Word cold-start)
    $docVerify = $word.Documents.Open($distDotm, $false, $true) # ReadOnly
    $componentCount = $docVerify.VBProject.VBComponents.Count
    $word.CustomizationContext = $docVerify
    $kbCount = $word.KeyBindings.Count
    if ($kbCount -lt 13) {
        throw "Expected at least 13 baked KeyBindings in .dotm, found $kbCount"
    }
    $hasCopyFmt = $false
    $hasPasteFmt = $false
    foreach ($kb in $word.KeyBindings) {
        if ($kb.KeyString -eq "Ctrl+Shift+C") { $hasCopyFmt = $true }
        if ($kb.KeyString -eq "Ctrl+Shift+V") { $hasPasteFmt = $true }
    }
    if (-not $hasCopyFmt -or -not $hasPasteFmt) {
        throw "Expected Ctrl+Shift+C and Ctrl+Shift+V Format Painter hotkeys to be baked into .dotm!"
    }
    $docVerify.Close(0)
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($docVerify) | Out-Null
    $docVerify = $null

    Write-Host "[OK] Verification passed: Word successfully opened the .dotm template." -ForegroundColor Green
    Write-Host "  -> Total VBComponents loaded: $componentCount" -ForegroundColor Green
    Write-Host "  -> Total KeyBindings baked: $kbCount" -ForegroundColor Green
}
catch {
    Write-Error "Build pipeline failed: $_"
    exit 1
}
finally {
    if ($docVerify -ne $null) {
        try { $docVerify.Close(0) } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($docVerify) | Out-Null
        $docVerify = $null
    }
    if ($doc -ne $null) {
        try { $doc.Close(0) } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null
        $doc = $null
    }
    if ($word -ne $null) {
        try { $word.Quit(0) } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
        $word = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# Prevent Word Fast-Boot cache from skipping Normal.dotm after headless COM runs
$bootKey = "HKCU:\Software\Microsoft\Office\16.0\Word\Boot"
if (Test-Path $bootKey) {
    Set-ItemProperty -Path $bootKey -Name "NormalGlobalDotDefault" -Value 0 -Type DWord -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $bootKey -Name "NormalGlobalDotTime" -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $bootKey -Name "NormalGlobalDotLength" -ErrorAction SilentlyContinue
}

$elapsedSec = [Math]::Round(([System.DateTime]::Now - $startTime).TotalSeconds, 2)
$fileSizeKb = [Math]::Round((Get-Item $distDotm).Length / 1024, 1)

Write-Host "`n=====================================================" -ForegroundColor Green
Write-Host "  BUILD SUCCEEDED in $elapsedSec s!" -ForegroundColor Green
Write-Host "  Artifact: $distDotm [$fileSizeKb KB]" -ForegroundColor Green
Write-Host "=====================================================" -ForegroundColor Green

if ($InstallToStartup) {
    Write-Host "`nInstalling to Microsoft Word STARTUP directory..." -ForegroundColor Cyan
    $startupDir = Join-Path $env:APPDATA "Microsoft\Word\STARTUP"
    if (-not (Test-Path $startupDir)) {
        New-Item -ItemType Directory -Path $startupDir -Force | Out-Null
    }
    $targetStartupFile = Join-Path $startupDir "ErzyshVBATools.dotm"
    Copy-Item -Path $distDotm -Destination $targetStartupFile -Force
    Write-Host "[OK] Successfully installed to: $targetStartupFile" -ForegroundColor Green
}
