$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$VersionFile = Join-Path $Root "VERSION"
$AppVersion = if (Test-Path $VersionFile) { (Get-Content $VersionFile -Raw).Trim() } else { "4.1.0" }

$Proj = Join-Path $Root "engine\zOfit.CadHost.Acad\zOfit.CadHost.Acad.csproj"
$BundleDir = Join-Path $Root "dist\bundle\zOfit.CadHost.bundle"
$ContentsDir = Join-Path $BundleDir "Contents"

Write-Host "============================================================="
Write-Host " zOfit.CadHost.bundle Builder v$AppVersion (AutoCAD 2021-2027+)"
Write-Host "============================================================="

dotnet build $Proj -c Release -m:1 --disable-build-servers
if ($LASTEXITCODE -ne 0) { throw "dotnet build zOfit.CadHost.Acad failed!" }

if (Test-Path $BundleDir) { Remove-Item $BundleDir -Recurse -Force }
New-Item -ItemType Directory -Path $ContentsDir -Force | Out-Null

$targets = @(
    @{ Tfm = "net48"; Folder = "Win64_2021_2024"; SeriesMin = "R24.0"; SeriesMax = "R24.3"; Desc = "AutoCAD 2021-2024 (.NET Framework 4.8)" },
    @{ Tfm = "net8.0-windows"; Folder = "Win64_2025_2026"; SeriesMin = "R25.0"; SeriesMax = "R25.1"; Desc = "AutoCAD 2025-2026 (.NET 8.0)" },
    @{ Tfm = "net10.0-windows"; Folder = "Win64_2027_Plus"; SeriesMin = "R26.0"; SeriesMax = "R29.9"; Desc = "AutoCAD 2027+ (.NET 10.0)" }
)

$forbiddenAcadDlls = @("AcCoreMgd.dll", "AcDbMgd.dll", "AcMgd.dll", "AcCui.dll", "acdbmgdbrep.dll")

$componentsXml = New-Object System.Text.StringBuilder
foreach ($t in $targets) {
    $srcBin = Join-Path $Root ("engine\zOfit.CadHost.Acad\bin\Release\" + $t.Tfm)
    if (-not (Test-Path $srcBin)) { throw "Missing build output directory: $srcBin" }

    $dstBin = Join-Path $ContentsDir $t.Folder
    New-Item -ItemType Directory -Path $dstBin -Force | Out-Null

    Get-ChildItem -Path $srcBin -File | Where-Object {
        $forbiddenAcadDlls -notcontains $_.Name
    } | ForEach-Object {
        Copy-Item $_.FullName (Join-Path $dstBin $_.Name) -Force
    }

    # Explicit assertion: Autodesk runtime DLLs must NEVER be redistributed inside bundle
    foreach ($fDll in $forbiddenAcadDlls) {
        if (Test-Path (Join-Path $dstBin $fDll)) {
            throw "Forbidden Autodesk DLL leaked into bundle: $dstBin\$fDll"
        }
    }

    $pluginDll = Join-Path $dstBin "zOfit.CadHost.Acad.dll"
    $coreDll = Join-Path $dstBin "zOfit.Cad.Core.dll"
    if (-not (Test-Path $pluginDll) -or -not (Test-Path $coreDll)) {
        throw "Missing zOfit.CadHost.Acad.dll or zOfit.Cad.Core.dll in $dstBin"
    }

    [void]$componentsXml.AppendLine("  <Components Description=`"$($t.Desc)`">")
    [void]$componentsXml.AppendLine("    <RuntimeRequirements OS=`"Win64`" Platform=`"AutoCAD*`" SeriesMin=`"$($t.SeriesMin)`" SeriesMax=`"$($t.SeriesMax)`" />")
    [void]$componentsXml.AppendLine("    <ComponentEntry AppName=`"zOfit.CadHost`" Version=`"$AppVersion`" ModuleName=`"./Contents/$($t.Folder)/zOfit.CadHost.Acad.dll`" AppDescription=`"zOfit Independent CAD MCP Host (TCP 9879)`" LoadOnAutoCADStartup=`"True`">")
    [void]$componentsXml.AppendLine("      <Commands GroupName=`"ZOFIT_CAD_MCP`">")
    [void]$componentsXml.AppendLine("        <Command Local=`"ZOFITMCP_STATUS`" Global=`"ZOFITMCP_STATUS`" />")
    [void]$componentsXml.AppendLine("        <Command Local=`"ZOFITMCP_START`" Global=`"ZOFITMCP_START`" />")
    [void]$componentsXml.AppendLine("        <Command Local=`"ZOFITMCP_STOP`" Global=`"ZOFITMCP_STOP`" />")
    [void]$componentsXml.AppendLine("        <Command Local=`"ZOFITMCP_PORT`" Global=`"ZOFITMCP_PORT`" />")
    [void]$componentsXml.AppendLine("      </Commands>")
    [void]$componentsXml.AppendLine("    </ComponentEntry>")
    [void]$componentsXml.AppendLine("  </Components>")
}

$manifestXml = @"
<?xml version="1.0" encoding="utf-8"?>
<ApplicationPackage SchemaVersion="1.0"
                    AutodeskProduct="AutoCAD"
                    Name="zOfit Independent CAD Host"
                    Description="Local TCP JSON-RPC bridge (port 9879) for zOfit QS Pro across AutoCAD 2021-2027+."
                    AppVersion="$AppVersion"
                    ProductCode="{9D4E8F10-4A31-4B52-9F80-Z0F17B041000}"
                    UpgradeCode="{9D4E8F10-4A31-4B52-9F80-Z0F17B000001}"
                    Author="zOfit QS Pro">
  <CompanyDetails Name="zOfit QS Pro" />
$($componentsXml.ToString().TrimEnd())
</ApplicationPackage>
"@

$pkgPath = Join-Path $BundleDir "PackageContents.xml"
[System.IO.File]::WriteAllText($pkgPath, $manifestXml, [System.Text.Encoding]::UTF8)

# Validate XML cleanly
[xml]$parsed = Get-Content $pkgPath -Raw -Encoding UTF8

# Package deterministic zip for offline 1-click installer embedding
Add-Type -AssemblyName System.IO.Compression.FileSystem
$BundleZip = Join-Path $Root "dist\bundle\zOfit.CadHost.bundle.zip"
if (Test-Path $BundleZip) { Remove-Item $BundleZip -Force }
[System.IO.Compression.ZipFile]::CreateFromDirectory(
    $BundleDir,
    $BundleZip,
    [System.IO.Compression.CompressionLevel]::Optimal,
    $false)
Write-Host "[BUNDLE][OK] Built $BundleDir & $BundleZip (3 targets: net48 + net8.0 + net10.0, 0 Autodesk DLL leaks)."
