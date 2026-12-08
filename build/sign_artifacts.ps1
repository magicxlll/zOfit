param(
    [Parameter(Mandatory = $true)]
    [string[]]$Artifacts,
    [string]$SignCertThumbprint = $env:ZOFIT_SIGN_CERT_THUMBPRINT,
    [string]$SignPfxPath = $env:ZOFIT_SIGN_PFX_PATH,
    [string]$SignPfxPasswordEnv = "ZOFIT_SIGN_PFX_PASSWORD",
    [string]$TimestampUrl = "http://timestamp.digicert.com",
    [switch]$SkipTimestamp,
    [switch]$RequireSigning
)

$ErrorActionPreference = "Stop"

# Optional convention path under $HOME/.zapp-secrets/zofit/codesign.pfx if env/param omitted
if ([string]::IsNullOrWhiteSpace($SignCertThumbprint) -and [string]::IsNullOrWhiteSpace($SignPfxPath)) {
    $defaultPfx = Join-Path $HOME ".zapp-secrets\zofit\codesign.pfx"
    if (Test-Path $defaultPfx) {
        $SignPfxPath = $defaultPfx
    }
}

$hasThumbprint = -not [string]::IsNullOrWhiteSpace($SignCertThumbprint)
$hasPfx = (-not [string]::IsNullOrWhiteSpace($SignPfxPath)) -and (Test-Path $SignPfxPath)

if (-not $hasThumbprint -and -not $hasPfx) {
    if ($RequireSigning) {
        throw "[SIGN][FAIL-CLOSED] -RequireSigning was specified, but neither -SignCertThumbprint (ZOFIT_SIGN_CERT_THUMBPRINT) nor an existing -SignPfxPath (ZOFIT_SIGN_PFX_PATH) was found."
    }
    Write-Host "[SIGN] No signing certificate configured; skipping Authenticode signing (unsigned local build)."
    exit 0
}

function Find-SignTool {
    $cmd = Get-Command "signtool.exe" -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }

    $kitsBase = Join-Path ${env:ProgramFiles(x86)} "Windows Kits\10\bin"
    if (Test-Path $kitsBase) {
        $candidates = Get-ChildItem -Path $kitsBase -Filter "signtool.exe" -Recurse -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -match "\\x64\\signtool\.exe$" } |
            Sort-Object FullName -Descending
        if ($candidates.Count -gt 0) {
            return $candidates[0].FullName
        }
    }
    return $null
}

$signTool = Find-SignTool
if (-not $signTool) {
    throw "[SIGN][FAIL-CLOSED] signtool.exe not found in PATH or Windows Kits 10 bin\\*\\x64."
}

$pfxPassword = ""
if ($hasPfx -and -not [string]::IsNullOrWhiteSpace($SignPfxPasswordEnv)) {
    $envVal = [Environment]::GetEnvironmentVariable($SignPfxPasswordEnv)
    if ($envVal) { $pfxPassword = $envVal }
}

Write-Host "[SIGN] Using signtool: $signTool"

foreach ($item in $Artifacts) {
    $resolved = Resolve-Path $item -ErrorAction SilentlyContinue
    if (-not $resolved) {
        throw "[SIGN][FAIL] Artifact not found: $item"
    }
    $filePath = $resolved.Path

    $args = New-Object System.Collections.Generic.List[string]
    $args.Add("sign")
    $args.Add("/fd")
    $args.Add("SHA256")

    if ($hasThumbprint) {
        $args.Add("/sha1")
        $args.Add($SignCertThumbprint.Trim())
    } else {
        $args.Add("/f")
        $args.Add($SignPfxPath)
        if (-not [string]::IsNullOrWhiteSpace($pfxPassword)) {
            $args.Add("/p")
            $args.Add($pfxPassword)
        }
    }

    if (-not $SkipTimestamp) {
        $args.Add("/tr")
        $args.Add($TimestampUrl)
        $args.Add("/td")
        $args.Add("SHA256")
    }

    $args.Add($filePath)

    & $signTool @args
    if ($LASTEXITCODE -ne 0) {
        throw "[SIGN][FAIL] signtool.exe failed with exit code $LASTEXITCODE on $filePath"
    }

    $sig = Get-AuthenticodeSignature -FilePath $filePath
    if (-not $sig -or -not $sig.SignerCertificate) {
        throw "[SIGN][FAIL] Post-sign verification found no certificate on $filePath"
    }
    Write-Host "[SIGN][OK] Signed $([System.IO.Path]::GetFileName($filePath)) | Status=$($sig.Status) | Thumbprint=$($sig.SignerCertificate.Thumbprint)"
}
