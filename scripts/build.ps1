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

if (-not (Test-Path $ribbonXmlPath)) {
    Write-Error "Ribbon XML file not found: $ribbonXmlPath"
    exit 1
}

if (-not (Test-Path $distDir)) {
    New-Item -ItemType Directory -Path $distDir -Force | Out-Null
}

# Remove existing build artifact if present
if (Test-Path $distDotm) {
    Remove-Item -Path $distDotm -Force
}

$startTime = [System.DateTime]::Now

Write-Host "`n[STEP 1/3] Compiling VBA modules via Microsoft Word COM..." -ForegroundColor Yellow

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0 # wdAlertsNone

try {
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
    $doc.Close()
    Write-Host "[OK] All VBA modules successfully imported and compiled." -ForegroundColor Green
}
catch {
    Write-Error "Error compiling VBA in Word COM: $_"
    exit 1
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host "`n[STEP 2/3] Injecting Fluent Ribbon XML (customUI14.xml)..." -ForegroundColor Yellow

$ribbonXmlContent = [System.IO.File]::ReadAllText($ribbonXmlPath, [System.Text.Encoding]::UTF8)

$zip = [System.IO.Compression.ZipFile]::Open($distDotm, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    # 1. Add/Update customUI/customUI14.xml
    $entry = $zip.GetEntry("customUI/customUI14.xml")
    if ($entry) { $entry.Delete() }
    $entry = $zip.CreateEntry("customUI/customUI14.xml", [System.IO.Compression.CompressionLevel]::Optimal)
    $writer = New-Object System.IO.StreamWriter($entry.Open(), [System.Text.Encoding]::UTF8)
    $writer.Write($ribbonXmlContent)
    $writer.Close()

    # 2. Update _rels/.rels to link customUI
    $relsEntry = $zip.GetEntry("_rels/.rels")
    if ($relsEntry) {
        $reader = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
        $relsContent = $reader.ReadToEnd()
        $reader.Close()

        if ($relsContent -notmatch "customUI/customUI14.xml") {
            $newRel = '<Relationship Id="rIdCustomUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
            $relsContent = $relsContent -replace '</Relationships>', "$newRel</Relationships>"

            $relsEntry.Delete()
            $newRelsEntry = $zip.CreateEntry("_rels/.rels", [System.IO.Compression.CompressionLevel]::Optimal)
            $writer = New-Object System.IO.StreamWriter($newRelsEntry.Open(), [System.Text.Encoding]::UTF8)
            $writer.Write($relsContent)
            $writer.Close()
        }
    }
    Write-Host "[OK] Fluent Ribbon XML injected successfully into OpenXML package." -ForegroundColor Green
}
catch {
    Write-Error "Failed injecting ribbon XML: $_"
    throw
}
finally {
    $zip.Dispose()
}

Write-Host "`n[STEP 3/3] Verifying build integrity..." -ForegroundColor Yellow

$wordVerify = New-Object -ComObject Word.Application
$wordVerify.Visible = $false
$wordVerify.DisplayAlerts = 0

try {
    $docVerify = $wordVerify.Documents.Open($distDotm, $false, $true) # ReadOnly
    $componentCount = $docVerify.VBProject.VBComponents.Count
    $wordVerify.CustomizationContext = $docVerify
    $kbCount = $wordVerify.KeyBindings.Count
    if ($kbCount -lt 11) {
        throw "Expected at least 11 baked KeyBindings in .dotm, found $kbCount"
    }
    $docVerify.Close(0)
    Write-Host "[OK] Verification passed: Word successfully opened the .dotm template." -ForegroundColor Green
    Write-Host "  -> Total VBComponents loaded: $componentCount" -ForegroundColor Green
    Write-Host "  -> Total KeyBindings baked: $kbCount" -ForegroundColor Green
}
catch {
    Write-Error "Verification failed: Word could not open the built .dotm: $_"
    exit 1
}
finally {
    $wordVerify.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wordVerify) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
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
