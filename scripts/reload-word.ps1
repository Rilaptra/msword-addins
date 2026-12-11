# ==============================================================================
#  ERZYSH VBA TOOLS - SAFE 1-CLICK WORD RESTART & RELOAD
#  1. Captures open documents, cursor positions, zoom, view & navigation pane
#  2. Safely saves & closes Word (aborts if an unnamed unsaved doc exists)
#  3. Builds (if sources are newer) & installs ErzyshVBATools.dotm to STARTUP
#  4. Relaunches Word and restores exact documents, view, and cursor position
# ==============================================================================

param(
    [switch]$ForceBuild = $false,
    [switch]$SkipBuild = $false
)

$ErrorActionPreference = "Stop"

$scriptDir = $PSScriptRoot
if (-not $scriptDir) { $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path }
$rootDir = (Resolve-Path (Join-Path $scriptDir "..")).Path
$distDotm = [System.IO.Path]::GetFullPath((Join-Path $rootDir "dist\ErzyshVBATools.dotm"))
$startupDir = Join-Path $env:APPDATA "Microsoft\Word\STARTUP"
$startupFile = Join-Path $startupDir "ErzyshVBATools.dotm"

# Record RepoPath in registry so Word's Ribbon button always finds this script
$regSysPath = "HKCU:\Software\VB and VBA Program Settings\ErzyshVBA\System"
if (-not (Test-Path $regSysPath)) {
    New-Item -Path $regSysPath -Force | Out-Null
}
Set-ItemProperty -Path $regSysPath -Name "RepoPath" -Value $rootDir

Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "   ERZYSH VBA TOOLS - SAFE WORD RESTART & RELOAD     " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan

$docStates = @()
$wordRunning = $false
$word = $null

try {
    $word = [Runtime.InteropServices.Marshal]::GetActiveObject("Word.Application")
    $wordRunning = $true
} catch {
    $wordRunning = $false
}

if ($wordRunning -and $word -ne $null) {
    Write-Host "[1/4] Capturing open Word documents & view state..." -ForegroundColor Yellow

    try {
        $activeFullName = ""
        if ($word.Documents.Count -gt 0) {
            try { $activeFullName = $word.ActiveDocument.FullName } catch {}
        }

        foreach ($doc in @($word.Documents)) {
            if ([string]::IsNullOrEmpty($doc.Path)) {
                $hasText = $false
                try { $hasText = ($doc.Content.Text.Trim().Length -gt 0) } catch {}
                if ((-not $doc.Saved) -or $hasText) {
                    Write-Host ""
                    Write-Host "[ABORT] Dokumen baru belum pernah disimpan: $($doc.Name)" -ForegroundColor Yellow
                    Write-Host "Simpan dokumen tersebut terlebih dahulu agar tidak hilang, lalu jalankan ulang." -ForegroundColor Yellow
                    Read-Host "Tekan Enter untuk keluar"
                    exit 1
                }
                continue
            }

            $win = $doc.ActiveWindow
            $selStart = 0
            $selEnd = 0
            $viewType = 3 # wdPrintView
            $zoomPct = 100
            $navPane = $false
            $winState = 0 # wdWindowStateNormal

            try {
                $selStart = $win.Selection.Start
                $selEnd = $win.Selection.End
                $viewType = [int]$win.View.Type
                $zoomPct = [int]$win.View.Zoom.Percentage
                $navPane = [bool]$win.DocumentMap
                $winState = [int]$win.WindowState
            } catch {}

            $docStates += [PSCustomObject]@{
                FullName       = $doc.FullName
                ReadOnly       = [bool]$doc.ReadOnly
                SelectionStart = $selStart
                SelectionEnd   = $selEnd
                ViewType       = $viewType
                ZoomPercentage = $zoomPct
                ShowNavPane    = $navPane
                WindowState    = $winState
                IsActive       = ($doc.FullName -eq $activeFullName)
            }
        }

        Write-Host "  -> Captured $($docStates.Count) document(s). Saving & closing Word..." -ForegroundColor DarkGray
        foreach ($doc in @($word.Documents)) {
            if (-not [string]::IsNullOrEmpty($doc.Path)) {
                if ((-not $doc.Saved) -and (-not $doc.ReadOnly)) {
                    $doc.Save()
                }
            }
            $doc.Close(0)
        }

        $word.Quit(0)
    }
    finally {
        if ($word -ne $null) {
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
            $word = $null
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }

    # Wait up to 15s for WINWORD processes to exit cleanly (150ms polling)
    $procs = $null
    for ($waited = 0; $waited -lt 100; $waited++) {
        $procs = Get-Process WINWORD -ErrorAction SilentlyContinue
        if (-not $procs) { break }
        Start-Sleep -Milliseconds 150
    }

    if ($procs) {
        $remainingVisible = $procs | Where-Object { $_.MainWindowHandle -ne 0 }
        if ($remainingVisible) {
            Write-Host ""
            Write-Host "[ABORT] Microsoft Word masih terbuka (mungkin ada dialog Save/Konfirmasi)." -ForegroundColor Yellow
            Write-Host "Tutup dialog di Word terlebih dahulu lalu jalankan ulang script ini." -ForegroundColor Yellow
            Read-Host "Tekan Enter untuk keluar"
            exit 1
        }
    }
    Write-Host "[OK] Word closed safely." -ForegroundColor Green
} else {
    Write-Host "[1/4] No active Word instance found. Proceeding to install..." -ForegroundColor DarkGray
}

# Bersihkan stale lock ~$Normal.dotm hanya jika tidak ada proses WINWORD yang berjalan
if (-not (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
    $staleNormalLock = Join-Path (Join-Path $env:APPDATA "Microsoft\Templates") '~$Normal.dotm'
    if (Test-Path $staleNormalLock) {
        Remove-Item $staleNormalLock -Force -ErrorAction SilentlyContinue
    }
}

# Step 2: Build if needed, then install to STARTUP
Write-Host "`n[2/4] Checking build & installing ErzyshVBATools.dotm to STARTUP..." -ForegroundColor Yellow

$needsBuild = $ForceBuild -or (-not (Test-Path $distDotm))
if ((-not $SkipBuild) -and (-not $needsBuild)) {
    $distTime = (Get-Item $distDotm).LastWriteTime
    $latestSrc = Get-ChildItem -Path (Join-Path $rootDir "src\vba\*.bas"), (Join-Path $rootDir "src\ribbon\customUI14.xml") |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($latestSrc -and $latestSrc.LastWriteTime -gt $distTime) {
        $needsBuild = $true
    }
}

if ($needsBuild) {
    Write-Host "  -> Source is newer or dist missing; running build.ps1 -InstallToStartup..." -ForegroundColor DarkGray
    & powershell -ExecutionPolicy Bypass -File (Join-Path $scriptDir "build.ps1") -InstallToStartup
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[ERROR] Build/install failed." -ForegroundColor Red
        Read-Host "Tekan Enter untuk keluar"
        exit 1
    }
} else {
    if (-not (Test-Path $startupDir)) {
        New-Item -ItemType Directory -Path $startupDir -Force | Out-Null
    }
    Copy-Item -Path $distDotm -Destination $startupFile -Force
    Write-Host "[OK] Installed latest dist/ErzyshVBATools.dotm directly to STARTUP." -ForegroundColor Green
}

# Step 3: Relaunch Word normally (NO /Automation -Embedding!) & restore documents + exact view
Write-Host "`n[3/4] Relaunching Microsoft Word & restoring view..." -ForegroundColor Yellow

# Ensure Word Fast-Boot cache never skips loading Normal.dotm (AutoText & personal macros)
$bootKey = "HKCU:\Software\Microsoft\Office\16.0\Word\Boot"
if (Test-Path $bootKey) {
    Set-ItemProperty -Path $bootKey -Name "NormalGlobalDotDefault" -Value 0 -Type DWord -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $bootKey -Name "NormalGlobalDotTime" -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $bootKey -Name "NormalGlobalDotLength" -ErrorAction SilentlyContinue
}

$firstLaunchDoc = $docStates | Where-Object { (Test-Path $_.FullName) -and (-not $_.ReadOnly) } | Select-Object -First 1
if ($firstLaunchDoc) {
    Start-Process "winword.exe" -ArgumentList ('"' + $firstLaunchDoc.FullName + '"') | Out-Null
} else {
    Start-Process "winword.exe" | Out-Null
}

$newWord = $null
for ($retry = 0; $retry -lt 75; $retry++) {
    Start-Sleep -Milliseconds 200
    try {
        $newWord = [Runtime.InteropServices.Marshal]::GetActiveObject("Word.Application")
        if ($newWord -ne $null) { break }
    } catch {}
}

if ($newWord -eq $null) {
    Write-Host "[WARN] Word sudah dibuka, tetapi gagal attach untuk memulihkan posisi kursor." -ForegroundColor Yellow
    exit 0
}

try {
    # Tunggu singkat hingga dokumen awal / add-in STARTUP siap dimuat
    if ($firstLaunchDoc) {
        for ($readyTry = 0; $readyTry -lt 15; $readyTry++) {
            try {
                if ($newWord.Documents.Count -ge 1) { break }
            } catch {}
            Start-Sleep -Milliseconds 100
        }
    } else {
        Start-Sleep -Milliseconds 250
    }

    $activeWin = $null
    foreach ($st in $docStates) {
        if (-not (Test-Path $st.FullName)) {
            Write-Host "  -> Skipping missing file: $($st.FullName)" -ForegroundColor DarkYellow
            continue
        }

        try {
            $reopened = $null
            foreach ($openDoc in @($newWord.Documents)) {
                if ($openDoc.FullName -eq $st.FullName) {
                    $reopened = $openDoc
                    break
                }
            }
            if ($reopened -eq $null) {
                $reopened = $newWord.Documents.Open($st.FullName, $false, $st.ReadOnly)
            }

            $win = $reopened.ActiveWindow
            try {
                $win.WindowState = $st.WindowState
                $win.View.Type = $st.ViewType
                $win.View.Zoom.Percentage = $st.ZoomPercentage
                $win.DocumentMap = $st.ShowNavPane

                $maxEnd = $reopened.Content.End
                $s = [Math]::Max(0, [Math]::Min($st.SelectionStart, $maxEnd))
                $e = [Math]::Max($s, [Math]::Min($st.SelectionEnd, $maxEnd))
                $reopened.Range($s, $e).Select()
                $win.ScrollIntoView($win.Selection.Range, $true)
            } catch {}

            if ($st.IsActive) {
                $activeWin = $win
            }
        } catch {
            Write-Host "  -> Failed to reopen $($st.FullName): $_" -ForegroundColor DarkYellow
        }
    }

    if ($activeWin -ne $null) {
        try { $activeWin.Activate() } catch {}
    }
    try { $newWord.Activate() } catch {}
}
finally {
    if ($newWord -ne $null) {
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($newWord) | Out-Null
        $newWord = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host "[4/4] Done! Word restarted with latest add-in and previous view restored." -ForegroundColor Green
