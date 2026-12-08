param(
    [ValidateSet("OfflineOnly", "CommercialOptIn")]
    [string]$DistributionProfile = "OfflineOnly"
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$VersionFile = Join-Path $Root "VERSION"
$AppVersion = if (Test-Path $VersionFile) { (Get-Content $VersionFile -Raw).Trim() } else { "0.0.0" }

Write-Host "============================================================="
Write-Host " zOfit QS Pro v$AppVersion ($DistributionProfile) - Release Builder"
Write-Host "============================================================="

Write-Host "`n[1/6] Running Unified Pre-Publish Gate (verify_all.ps1)..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\verify_all.ps1")
if ($LASTEXITCODE -ne 0) { throw "verify_all.ps1 failed!" }

Write-Host "`n[2/6] Publishing single-file zofit-engine.exe..."
dotnet publish (Join-Path $Root "engine\zOfit.Engine\zOfit.Engine.csproj") `
    -c Release -r win-x64 --self-contained true `
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:ZofitDistributionProfile=$DistributionProfile `
    -o (Join-Path $Root "dist\engine")
if ($LASTEXITCODE -ne 0) { throw "dotnet publish engine failed!" }

Write-Host "`n[3/6] Building zOfit_QS_Pro.xlam + CustomUI14 Ribbon..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\build_xlam.ps1")
if ($LASTEXITCODE -ne 0) { throw "build_xlam.ps1 failed!" }

Write-Host "`n[4/6] Running v1.0 Baseline & v2+ E2E Excel COM Verification..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_xlam.ps1")
if ($LASTEXITCODE -ne 0) { throw "test_xlam.ps1 failed!" }
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_v2_e2e.ps1")
if ($LASTEXITCODE -ne 0) { throw "test_v2_e2e.ps1 failed!" }

Write-Host "`n[5/6] Packaging 1-Click Installer zOfit_QS_Pro_Setup.exe..."
dotnet publish (Join-Path $Root "installer\zOfit.Installer\zOfit.Installer.csproj") `
    -c Release -r win-x64 --self-contained true `
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:ZofitDistributionProfile=$DistributionProfile `
    -o (Join-Path $Root "dist\setup")
if ($LASTEXITCODE -ne 0) { throw "dotnet publish installer failed!" }

Write-Host "`n[6/6] Running Golden BHFLEX + Installer SHA256 + UIAutomation Gate..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_golden_bhflex.ps1")
if ($LASTEXITCODE -ne 0) { throw "test_golden_bhflex.ps1 failed!" }

$setupExe = Join-Path $Root "dist\setup\zOfit_QS_Pro_Setup.exe"
$sizeMb = [math]::Round((Get-Item $setupExe).Length / 1MB, 2)
Write-Host "`nRELEASE COMPLETE! v$AppVersion ($DistributionProfile) Installer: $setupExe ($sizeMb MB)"
