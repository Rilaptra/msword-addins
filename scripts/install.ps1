# ==============================================================================
#  ERZYSH VBA TOOLS - INSTALL SCRIPT
#  Builds and installs ErzyshVBATools.dotm to Microsoft Word STARTUP folder.
# ==============================================================================

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$buildScript = Join-Path $scriptDir "build.ps1"

Write-Host "Running build and installing to Microsoft Word STARTUP directory..." -ForegroundColor Cyan
& powershell -ExecutionPolicy Bypass -File $buildScript -InstallToStartup
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
