param(
    [ValidateSet("debug", "release")]
    [string]$Channel = "debug",
    [string]$ManifestInput = "",
    [string]$OutputDir = "",
    [string]$DownloadUrl = "",
    [string]$ReleaseNotes = ""
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot

if ([string]::IsNullOrWhiteSpace($ManifestInput)) {
    $ManifestInput = Join-Path $Root "dist\setup\release-manifest.json"
}
if (-not (Test-Path $ManifestInput)) {
    throw "Missing release-manifest.json at $ManifestInput. Run build/build_release.ps1 first."
}

$release = Get-Content $ManifestInput -Raw -Encoding UTF8 | ConvertFrom-Json
$sha = [string]$release.sha256
if ($sha -notmatch "^[0-9a-fA-F]{64}$") {
    throw "Invalid or missing 64-hex sha256 in $ManifestInput"
}

if ([string]::IsNullOrWhiteSpace($DownloadUrl)) {
    $ver = [string]$release.version
    $DownloadUrl = "https://zapi.zit.io.vn/ota/zofit/$Channel/zOfit_QS_Pro_Setup_$ver.exe"
}

if (-not [Uri]::TryCreate($DownloadUrl, [UriKind]::Absolute, [ref]([Uri]$null))) {
    throw "Invalid DownloadUrl: $DownloadUrl"
}
$uri = [Uri]$DownloadUrl
$hostLower = $uri.Host.ToLowerInvariant()
$trusted = ($uri.Scheme -eq "https") -and (
    $hostLower -eq "zapi.zit.io.vn" -or
    $hostLower.EndsWith(".zit.io.vn") -or
    $hostLower -eq "github.com" -or
    $hostLower -eq "objects.githubusercontent.com" -or
    $hostLower -eq "release-assets.githubusercontent.com"
)
if (-not $trusted) {
    throw "DownloadUrl rejected by OTA HTTPS allowlist: $DownloadUrl"
}

if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = Join-Path $Root "dist\ota"
}
if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

$targetFile = if ($Channel -eq "debug") { "version-debug.json" } else { "version.json" }
$outPath = Join-Path $OutputDir $targetFile

$otaObj = [ordered]@{
    appId = "zofit"
    version = [string]$release.version
    channel = $Channel
    downloadUrl = $DownloadUrl
    sha256 = $sha.ToLowerInvariant()
    releaseNotes = $ReleaseNotes
    publishedAtUtc = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
}

[System.IO.File]::WriteAllText($outPath, ($otaObj | ConvertTo-Json -Depth 4), [System.Text.Encoding]::UTF8)
Write-Host "[OTA][OK] Published $Channel manifest -> $outPath (version=$($otaObj.version), sha256=$($otaObj.sha256))"
