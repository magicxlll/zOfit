param(
    [switch]$DryRun,
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$SourceBundle = Join-Path $Root "dist\bundle\zOfit.CadHost.bundle"
$PluginsRoot = Join-Path $env:APPDATA "Autodesk\ApplicationPlugins"
$TargetBundle = Join-Path $PluginsRoot "zOfit.CadHost.bundle"

if ($Uninstall) {
    if ($DryRun) {
        Write-Host "[DRY-RUN] Would remove: $TargetBundle"
        exit 0
    }
    if (Test-Path $TargetBundle) {
        Remove-Item $TargetBundle -Recurse -Force
        Write-Host "[OK] Uninstalled $TargetBundle"
    } else {
        Write-Host "[OK] Nothing to uninstall ($TargetBundle not present)."
    }
    exit 0
}

if (-not (Test-Path (Join-Path $SourceBundle "PackageContents.xml"))) {
    throw "Missing built bundle at $SourceBundle. Run build/build_cad_bundle.ps1 first."
}

if ($DryRun) {
    Write-Host "[DRY-RUN] Source bundle: $SourceBundle"
    Write-Host "[DRY-RUN] Target Autodesk ApplicationPlugins: $TargetBundle"
    exit 0
}

if (-not (Test-Path $PluginsRoot)) {
    New-Item -ItemType Directory -Path $PluginsRoot -Force | Out-Null
}
if (Test-Path $TargetBundle) {
    Remove-Item $TargetBundle -Recurse -Force
}
Copy-Item -Path $SourceBundle -Destination $TargetBundle -Recurse -Force
Write-Host "[OK] Installed zOfit.CadHost.bundle to $TargetBundle (AutoCAD 2021-2027+ will auto-load on next start)."
