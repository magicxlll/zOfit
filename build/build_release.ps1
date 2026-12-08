param(
    [ValidateSet("OfflineOnly", "CommercialOptIn")]
    [string]$DistributionProfile = "OfflineOnly",
    [string]$SignCertThumbprint = $env:ZOFIT_SIGN_CERT_THUMBPRINT,
    [string]$SignPfxPath = $env:ZOFIT_SIGN_PFX_PATH,
    [string]$SignPfxPasswordEnv = "ZOFIT_SIGN_PFX_PASSWORD",
    [string]$TimestampUrl = "http://timestamp.digicert.com",
    [switch]$SkipTimestamp,
    [switch]$RequireSigning
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$VersionFile = Join-Path $Root "VERSION"
$AppVersion = if (Test-Path $VersionFile) { (Get-Content $VersionFile -Raw).Trim() } else { "0.0.0" }
$SignScript = Join-Path $Root "build\sign_artifacts.ps1"

function Invoke-OptionalSigning {
    param([string[]]$ArtifactPaths)
    $shouldSign = $RequireSigning -or (-not [string]::IsNullOrWhiteSpace($SignCertThumbprint)) -or (-not [string]::IsNullOrWhiteSpace($SignPfxPath))
    if (-not $shouldSign) {
        $defaultPfx = Join-Path $HOME ".zapp-secrets\zofit\codesign.pfx"
        if (Test-Path $defaultPfx) { $shouldSign = $true }
    }
    if (-not $shouldSign) {
        Write-Host "[SIGN] Unsigned local build (no signing parameters supplied)."
        return
    }
    $signArgs = @(
        "-ExecutionPolicy", "Bypass",
        "-File", $SignScript,
        "-Artifacts"
    ) + $ArtifactPaths + @(
        "-SignPfxPasswordEnv", $SignPfxPasswordEnv,
        "-TimestampUrl", $TimestampUrl
    )
    if (-not [string]::IsNullOrWhiteSpace($SignCertThumbprint)) { $signArgs += @("-SignCertThumbprint", $SignCertThumbprint) }
    if (-not [string]::IsNullOrWhiteSpace($SignPfxPath)) { $signArgs += @("-SignPfxPath", $SignPfxPath) }
    if ($SkipTimestamp) { $signArgs += "-SkipTimestamp" }
    if ($RequireSigning) { $signArgs += "-RequireSigning" }
    powershell @signArgs
    if ($LASTEXITCODE -ne 0) { throw "sign_artifacts.ps1 failed!" }
}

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

$engineExe = Join-Path $Root "dist\engine\zofit-engine.exe"
Invoke-OptionalSigning -ArtifactPaths @($engineExe)

Write-Host "`n[3/6] Building zOfit_QS_Pro.xlam + CustomUI14 Ribbon..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\build_xlam.ps1")
if ($LASTEXITCODE -ne 0) { throw "build_xlam.ps1 failed!" }

Write-Host "`n[4/6] Running v1.0 Baseline & v2+ E2E Excel COM Verification..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_xlam.ps1")
if ($LASTEXITCODE -ne 0) { throw "test_xlam.ps1 failed!" }
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_v2_e2e.ps1")
if ($LASTEXITCODE -ne 0) { throw "test_v2_e2e.ps1 failed!" }

Write-Host "`n[4.5/6] Building Multi-Target AutoCAD .bundle (net48/net8/net10) & zOfit.McpServer..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\build_cad_bundle.ps1")
if ($LASTEXITCODE -ne 0) { throw "build_cad_bundle.ps1 failed!" }

dotnet publish (Join-Path $Root "engine\zOfit.McpServer\zOfit.McpServer.csproj") `
    -c Release -r win-x64 --self-contained true `
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:ZofitDistributionProfile=$DistributionProfile `
    -o (Join-Path $Root "dist\mcp")
if ($LASTEXITCODE -ne 0) { throw "dotnet publish mcp failed!" }

$mcpExe = Join-Path $Root "dist\mcp\zofit-mcp.exe"
Invoke-OptionalSigning -ArtifactPaths @($mcpExe)

Write-Host "`n[5/6] Packaging 1-Click Installer zOfit_QS_Pro_Setup.exe..."
dotnet publish (Join-Path $Root "installer\zOfit.Installer\zOfit.Installer.csproj") `
    -c Release -r win-x64 --self-contained true `
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:ZofitDistributionProfile=$DistributionProfile `
    -o (Join-Path $Root "dist\setup")
if ($LASTEXITCODE -ne 0) { throw "dotnet publish installer failed!" }

$setupExe = Join-Path $Root "dist\setup\zOfit_QS_Pro_Setup.exe"
Invoke-OptionalSigning -ArtifactPaths @($setupExe)

$setupHash = (Get-FileHash $setupExe -Algorithm SHA256).Hash.ToLowerInvariant()
$engineHash = (Get-FileHash (Join-Path $Root "dist\engine\zofit-engine.exe") -Algorithm SHA256).Hash.ToLowerInvariant()
$xlamHash = (Get-FileHash (Join-Path $Root "dist\zOfit_QS_Pro.xlam") -Algorithm SHA256).Hash.ToLowerInvariant()
$bundleZipHash = (Get-FileHash (Join-Path $Root "dist\bundle\zOfit.CadHost.bundle.zip") -Algorithm SHA256).Hash.ToLowerInvariant()
$mcpHash = (Get-FileHash $mcpExe -Algorithm SHA256).Hash.ToLowerInvariant()
$setupSig = Get-AuthenticodeSignature -FilePath $setupExe -ErrorAction SilentlyContinue
$isSigned = ($null -ne $setupSig -and $null -ne $setupSig.SignerCertificate)

$shaFile = "$setupExe.sha256"
[System.IO.File]::WriteAllText($shaFile, "$setupHash  zOfit_QS_Pro_Setup.exe`n", [System.Text.Encoding]::UTF8)

$manifestObj = [ordered]@{
    appId = "zofit"
    version = $AppVersion
    distributionProfile = $DistributionProfile
    builtAtUtc = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    signed = $isSigned
    installerFile = "zOfit_QS_Pro_Setup.exe"
    sizeBytes = (Get-Item $setupExe).Length
    sha256 = $setupHash
    engineSha256 = $engineHash
    xlamSha256 = $xlamHash
    bundleZipSha256 = $bundleZipHash
    mcpSha256 = $mcpHash
}
$manifestPath = Join-Path $Root "dist\setup\release-manifest.json"
[System.IO.File]::WriteAllText($manifestPath, ($manifestObj | ConvertTo-Json -Depth 4), [System.Text.Encoding]::UTF8)
Write-Host "[MANIFEST] Wrote $manifestPath & $shaFile (sha256=$setupHash)"

Write-Host "`n[6/6] Running Golden BHFLEX + Installer SHA256 + UIAutomation Gate..."
powershell -ExecutionPolicy Bypass -File (Join-Path $Root "build\test_golden_bhflex.ps1")
if ($LASTEXITCODE -ne 0) { throw "test_golden_bhflex.ps1 failed!" }

$sizeMb = [math]::Round((Get-Item $setupExe).Length / 1MB, 2)
Write-Host "`nRELEASE COMPLETE! v$AppVersion ($DistributionProfile) Installer: $setupExe ($sizeMb MB)"
