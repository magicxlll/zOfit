$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $PSScriptRoot
$BatPath = Join-Path $Root "install_addin.bat"

if (-not (Test-Path $BatPath)) {
    throw "Missing install_addin.bat at $BatPath"
}

$batRaw = Get-Content $BatPath -Raw -Encoding UTF8
$forbiddenDrive = "D:" + "\\03_APP"
$forbiddenUser = "C:" + "\\Users\\"
if ($batRaw.Contains($forbiddenDrive) -or $batRaw.Contains($forbiddenUser)) {
    throw "install_addin.bat contains hardcoded local path!"
}

Write-Host "Running install_addin.bat --dry-run --silent..."
$output = & cmd /c "`"$BatPath`" --dry-run --silent" 2>&1
$exitCode = $LASTEXITCODE
$outputText = ($output | Out-String)

if ($exitCode -ne 0) {
    throw "install_addin.bat --dry-run --silent failed with exit code $exitCode`n$outputText"
}

if ($outputText -notmatch "zOfit_QS_Pro\.xlam") {
    throw "Expected dry-run output to reference zOfit_QS_Pro.xlam.`n$outputText"
}

if ($outputText -notmatch "Target AddIns dir") {
    throw "Expected dry-run output to show Target AddIns dir.`n$outputText"
}

Write-Host "[OK] install_addin.bat --dry-run --silent PASSED:"
Write-Host $outputText.Trim()
