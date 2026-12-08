param(
    [switch]$WithExcelCom
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$VersionFile = Join-Path $Root "VERSION"
$AppVersion = if (Test-Path $VersionFile) { (Get-Content $VersionFile -Raw).Trim() } else { "0.0.0" }

Write-Host "=========================================================="
Write-Host " zOfit QS Pro v$AppVersion - Unified Quality Gate (verify_all)"
Write-Host "=========================================================="

# 1. .NET 8 xUnit Engine Tests
Write-Host "`n[1/5] Running .NET 8 xUnit tests..."
dotnet test (Join-Path $Root "engine\zOfit.Engine.Tests\zOfit.Engine.Tests.csproj") --verbosity minimal
if ($LASTEXITCODE -ne 0) { throw "dotnet test failed!" }

# 2. 3-Tier Memory Health Gate
Write-Host "`n[2/5] Running 3-Tier Memory Health Gate..."
python (Join-Path $Root "scripts\check_memory_health.py")
if ($LASTEXITCODE -ne 0) { throw "check_memory_health.py failed!" }

# 3. Pure-ASCII VBA + CustomUI14 XML Validation
Write-Host "`n[3/5] Verifying Pure-ASCII VBA (<=127) and Ribbon XML..."
$vbaFiles = Get-ChildItem (Join-Path $Root "src\vba") -File
foreach ($vf in $vbaFiles) {
    $bytes = [System.IO.File]::ReadAllBytes($vf.FullName)
    foreach ($b in $bytes) {
        if ($b -gt 127) {
            throw "Non-ASCII byte ($b) detected in $($vf.Name)!"
        }
    }
}
$ribbonXml = Join-Path $Root "src\ribbon\customUI14.xml"
python -c @"
import xml.etree.ElementTree as ET
raw = open(r'$ribbonXml', encoding='utf-8').read()
root = ET.fromstring(raw)
ns = {'ui': 'http://schemas.microsoft.com/office/2009/07/customui'}
for menu in root.findall('.//ui:menu', ns):
    bad = menu.findall('ui:separator', ns)
    assert not bad, 'Use <menuSeparator /> inside <menu>, never <separator />'
print('[OK] Pure-ASCII VBA (' + str($($vbaFiles.Count)) + ' files) & valid Ribbon XML.')
"@
if ($LASTEXITCODE -ne 0) { throw "VBA/Ribbon validation failed!" }

# 4. Zero-PII & Hardcoded Dev Path Scan
Write-Host "`n[4/5] Scanning for hardcoded dev paths & secret leaks..."
$badHits = @()
$scanTargets = @()
$scanTargets += Get-ChildItem (Join-Path $Root "build\*.ps1") -File
$batFile = Join-Path $Root "install_addin.bat"
if (Test-Path $batFile) { $scanTargets += Get-Item $batFile }
foreach ($docName in @("AGENTS.md", "GEMINI.md", "PROJECT_MEMORY.md", "CONSTRAINTS.md", "docs\LESSONS_LEARNED.md")) {
    $p = Join-Path $Root $docName
    if (Test-Path $p) { $scanTargets += Get-Item $p }
}
$tokenPatterns = @(
    ('ghp' + '_[A-Za-z0-9]{6,}'),
    ('github_pat' + '_[A-Za-z0-9_]{6,}'),
    ('gho' + '_[A-Za-z0-9]{6,}'),
    ('-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----'),
    ('/Volumes' + '/'),
    ('C:\\\\?Users\\\\?')
)
foreach ($f in $scanTargets) {
    if ($f.Name -eq "verify_all.ps1") { continue }
    $txt = Get-Content $f.FullName -Raw -Encoding UTF8
    foreach ($rx in $tokenPatterns) {
        if ($txt -match $rx) {
            $badHits += "$($f.Name): matched forbidden pattern $rx"
        }
    }
    if ($f.Extension -in @(".ps1", ".bat") -and ($txt -match 'D:\\03_APP' -or $txt -match 'D:\\01_MEGADNC')) {
        $badHits += "$($f.Name): hardcoded local drive path detected"
    }
}
if ($badHits.Count -gt 0) {
    throw ("Zero-PII / Portable Path scan failed:`n" + ($badHits -join "`n"))
}
Write-Host "[OK] Zero-PII & portable path scan passed ($($scanTargets.Count) files)."

# 5. Optional Excel COM & Golden BHFLEX Gate
if ($WithExcelCom) {
    Write-Host "`n[5/5] Running Excel COM E2E & Golden BHFLEX verification..."
    powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\build_xlam.ps1")
    if ($LASTEXITCODE -ne 0) { throw "build_xlam.ps1 failed!" }
    powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_xlam.ps1")
    if ($LASTEXITCODE -ne 0) { throw "test_xlam.ps1 failed!" }
    powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_v2_e2e.ps1")
    if ($LASTEXITCODE -ne 0) { throw "test_v2_e2e.ps1 failed!" }

    $setupExe = Join-Path $Root "dist\setup\zOfit_QS_Pro_Setup.exe"
    $engExe = Join-Path $Root "dist\engine\zofit-engine.exe"
    if ((Test-Path $setupExe) -and (Test-Path $engExe)) {
        powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_golden_bhflex.ps1")
        if ($LASTEXITCODE -ne 0) { throw "test_golden_bhflex.ps1 failed!" }
    } else {
        Write-Host "[INFO] Skipped test_golden_bhflex.ps1 (run build_release.ps1 to publish engine/setup first)."
    }
} else {
    Write-Host "`n[5/5] Excel COM checks skipped (pass -WithExcelCom to run live Excel verification)."
}

Write-Host "`nALL QUALITY GATES PASSED (v$AppVersion)!"
