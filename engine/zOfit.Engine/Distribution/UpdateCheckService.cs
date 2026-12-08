using System.Net.Http;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ZOfit.Engine.Distribution;

public sealed class OtaManifestDto
{
    public string AppId { get; set; } = ZofitDistributionConfig.AppId;
    public string Version { get; set; } = string.Empty;
    public string Channel { get; set; } = "release";
    public string DownloadUrl { get; set; } = string.Empty;
    public string Sha256 { get; set; } = string.Empty;
    public string ReleaseNotes { get; set; } = string.Empty;
    public string PublishedAtUtc { get; set; } = string.Empty;
}

public sealed class UpdateCheckRequest
{
    public string Channel { get; set; } = "release";
    public string ManifestUrlOverride { get; set; } = string.Empty;
    public string CurrentVersion { get; set; } = string.Empty;
}

public sealed class UpdateCheckResponse
{
    public string Profile { get; set; } = string.Empty;
    public bool OtaEnabled { get; set; }
    public bool UpdateAvailable { get; set; }
    public string CurrentVersion { get; set; } = string.Empty;
    public string LatestVersion { get; set; } = string.Empty;
    public string Channel { get; set; } = "release";
    public string DownloadUrl { get; set; } = string.Empty;
    public string Sha256 { get; set; } = string.Empty;
    public string ReleaseNotes { get; set; } = string.Empty;
    public string Message { get; set; } = string.Empty;
}

/// <summary>
/// Fail-closed dual-channel OTA checker (HTTPS allowlist, mandatory 64-hex SHA-256, anti-loop SemVer).
/// Makes zero network connections when <see cref="DistributionProfile.OfflineOnly"/> is active.
/// </summary>
public static partial class UpdateCheckService
{
    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNameCaseInsensitive = true
    };

    [GeneratedRegex("^[0-9a-fA-F]{64}$")]
    private static partial Regex Sha256HexRegex();

    [GeneratedRegex(@"^(?<maj>\d+)\.(?<min>\d+)\.(?<pat>\d+)")]
    private static partial Regex SemVerPrefixRegex();

    public static bool IsTrustedUpdateUrl(string? url)
    {
        if (string.IsNullOrWhiteSpace(url)) return false;
        if (!Uri.TryCreate(url.Trim(), UriKind.Absolute, out var uri)) return false;
        if (!string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)) return false;

        string host = uri.Host.ToLowerInvariant();
        if (host == "zapi.zit.io.vn" || host.EndsWith(".zit.io.vn", StringComparison.Ordinal))
            return true;

        if (host == "github.com" ||
            host == "objects.githubusercontent.com" ||
            host == "release-assets.githubusercontent.com")
            return true;

        return false;
    }

    public static bool IsValidSha256Hex(string? sha256)
    {
        return !string.IsNullOrWhiteSpace(sha256) && Sha256HexRegex().IsMatch(sha256.Trim());
    }

    public static int CompareSemVer(string localVersion, string remoteVersion)
    {
        var l = ParseSemVer(localVersion);
        var r = ParseSemVer(remoteVersion);
        int c = l.Major.CompareTo(r.Major);
        if (c != 0) return c;
        c = l.Minor.CompareTo(r.Minor);
        if (c != 0) return c;
        return l.Patch.CompareTo(r.Patch);
    }

    private static (int Major, int Minor, int Patch) ParseSemVer(string version)
    {
        var m = SemVerPrefixRegex().Match((version ?? string.Empty).Trim().TrimStart('v', 'V'));
        if (!m.Success)
            throw new FormatException($"Invalid semantic version string: '{version}'");

        return (
            int.Parse(m.Groups["maj"].Value),
            int.Parse(m.Groups["min"].Value),
            int.Parse(m.Groups["pat"].Value)
        );
    }

    public static UpdateCheckResponse EvaluateManifest(
        string currentVersion,
        OtaManifestDto manifest,
        string expectedChannel = "release",
        DistributionProfile profile = DistributionProfile.CommercialOptIn)
    {
        if (manifest == null)
            throw new InvalidOperationException("OTA manifest payload is empty.");

        if (!IsTrustedUpdateUrl(manifest.DownloadUrl))
            throw new InvalidOperationException($"Blocked untrusted OTA download URL: {manifest.DownloadUrl}");

        if (!IsValidSha256Hex(manifest.Sha256))
            throw new InvalidOperationException("Blocked OTA manifest due to missing or invalid 64-hex SHA-256 checksum.");

        string normalizedChannel = string.Equals(expectedChannel, "debug", StringComparison.OrdinalIgnoreCase)
            ? "debug"
            : "release";

        int cmp = CompareSemVer(currentVersion, manifest.Version);
        bool hasNewer = cmp < 0; // Anti-loop: never offer update if remote <= local

        return new UpdateCheckResponse
        {
            Profile = profile.ToString(),
            OtaEnabled = true,
            UpdateAvailable = hasNewer,
            CurrentVersion = currentVersion,
            LatestVersion = manifest.Version.Trim(),
            Channel = normalizedChannel,
            DownloadUrl = manifest.DownloadUrl.Trim(),
            Sha256 = manifest.Sha256.Trim().ToLowerInvariant(),
            ReleaseNotes = manifest.ReleaseNotes ?? string.Empty,
            Message = hasNewer
                ? $"Có phiên bản mới v{manifest.Version.Trim()} ({normalizedChannel})."
                : $"Đang dùng phiên bản mới nhất (v{currentVersion})."
        };
    }

    public static bool VerifyFileSha256(string filePath, string expectedSha256Hex)
    {
        if (!File.Exists(filePath) || !IsValidSha256Hex(expectedSha256Hex))
            return false;

        using var stream = File.OpenRead(filePath);
        byte[] hash = SHA256.HashData(stream);
        string actual = Convert.ToHexString(hash).ToLowerInvariant();
        return string.Equals(actual, expectedSha256Hex.Trim(), StringComparison.OrdinalIgnoreCase);
    }

    public static async Task<UpdateCheckResponse> CheckForUpdateAsync(
        UpdateCheckRequest req,
        string currentVersion,
        DistributionProfile? profileOverride = null,
        HttpMessageHandler? handler = null,
        CancellationToken ct = default)
    {
        var profile = profileOverride ?? ZofitDistributionConfig.CurrentProfile;
        string channel = string.Equals(req.Channel, "debug", StringComparison.OrdinalIgnoreCase)
            ? "debug"
            : "release";
        string localVer = string.IsNullOrWhiteSpace(req.CurrentVersion) ? currentVersion : req.CurrentVersion.Trim();

        if (profile == DistributionProfile.OfflineOnly)
        {
            return new UpdateCheckResponse
            {
                Profile = DistributionProfile.OfflineOnly.ToString(),
                OtaEnabled = false,
                UpdateAvailable = false,
                CurrentVersion = localVer,
                LatestVersion = localVer,
                Channel = channel,
                Message = "Chế độ Offline nội bộ (OfflineOnly): OTA bị tắt hoàn toàn, không kết nối Internet."
            };
        }

        string manifestUrl = !string.IsNullOrWhiteSpace(req.ManifestUrlOverride)
            ? req.ManifestUrlOverride.Trim()
            : (channel == "debug"
                ? ZofitDistributionConfig.DebugManifestUrl
                : ZofitDistributionConfig.ReleaseManifestUrl);

        if (!IsTrustedUpdateUrl(manifestUrl))
            throw new InvalidOperationException($"Blocked untrusted OTA manifest URL: {manifestUrl}");

        using var client = handler != null
            ? new HttpClient(handler, disposeHandler: false)
            : new HttpClient();
        client.Timeout = TimeSpan.FromSeconds(15);

        string json = await client.GetStringAsync(manifestUrl, ct).ConfigureAwait(false);
        var manifest = JsonSerializer.Deserialize<OtaManifestDto>(json, JsonOpts)
                       ?? throw new InvalidDataException("Invalid OTA manifest JSON.");

        return EvaluateManifest(localVer, manifest, channel, profile);
    }
}
