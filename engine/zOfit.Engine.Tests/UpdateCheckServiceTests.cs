using System.Net;
using System.Net.Http;
using System.Text;
using Xunit;
using ZOfit.Engine.Distribution;

namespace ZOfit.Engine.Tests;

public class UpdateCheckServiceTests
{
    private sealed class ThrowingHandler : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
            => throw new InvalidOperationException("Network access must not occur in OfflineOnly mode.");
    }

    private sealed class StubJsonHandler : HttpMessageHandler
    {
        private readonly string _json;
        public StubJsonHandler(string json) => _json = json;

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(_json, Encoding.UTF8, "application/json")
            });
        }
    }

    [Fact]
    public async Task OfflineOnly_Makes_Zero_Http_Requests()
    {
        var res = await UpdateCheckService.CheckForUpdateAsync(
            new UpdateCheckRequest { Channel = "release" },
            "4.0.0",
            DistributionProfile.OfflineOnly,
            new ThrowingHandler());

        Assert.False(res.OtaEnabled);
        Assert.False(res.UpdateAvailable);
        Assert.Equal("OfflineOnly", res.Profile);
    }

    [Fact]
    public void Rejects_Http_And_Untrusted_Urls_FailClosed()
    {
        string validSha = new string('a', 64);

        Assert.Throws<InvalidOperationException>(() =>
            UpdateCheckService.EvaluateManifest("4.0.0", new OtaManifestDto
            {
                Version = "4.1.0",
                DownloadUrl = "http://zapi.zit.io.vn/ota/setup.exe",
                Sha256 = validSha
            }));

        Assert.Throws<InvalidOperationException>(() =>
            UpdateCheckService.EvaluateManifest("4.0.0", new OtaManifestDto
            {
                Version = "4.1.0",
                DownloadUrl = "https://evil.example.com/setup.exe",
                Sha256 = validSha
            }));
    }

    [Fact]
    public void Rejects_Missing_Or_Invalid_Sha256_FailClosed()
    {
        Assert.Throws<InvalidOperationException>(() =>
            UpdateCheckService.EvaluateManifest("4.0.0", new OtaManifestDto
            {
                Version = "4.1.0",
                DownloadUrl = "https://zapi.zit.io.vn/ota/zofit/setup.exe",
                Sha256 = "short-hash"
            }));
    }

    [Fact]
    public void AntiLoop_Skips_Equal_Or_Older_Remote_Version()
    {
        string validSha = new string('b', 64);

        var same = UpdateCheckService.EvaluateManifest("4.0.0", new OtaManifestDto
        {
            Version = "4.0.0",
            DownloadUrl = "https://zapi.zit.io.vn/ota/zofit/setup.exe",
            Sha256 = validSha
        });
        Assert.False(same.UpdateAvailable);

        var older = UpdateCheckService.EvaluateManifest("4.0.0", new OtaManifestDto
        {
            Version = "3.9.9",
            DownloadUrl = "https://zapi.zit.io.vn/ota/zofit/setup.exe",
            Sha256 = validSha
        });
        Assert.False(older.UpdateAvailable);
    }

    [Fact]
    public async Task CommercialOptIn_Evaluates_Trusted_Manifest_And_Verifies_TempFile_Sha256()
    {
        string tmp = Path.Combine(Path.GetTempPath(), $"zofit_ota_test_{Guid.NewGuid():N}.bin");
        await File.WriteAllTextAsync(tmp, "zofit-ota-payload");
        try
        {
            byte[] hash = System.Security.Cryptography.SHA256.HashData(await File.ReadAllBytesAsync(tmp));
            string hex = Convert.ToHexString(hash).ToLowerInvariant();
            string manifestJson = $$"""
            {
              "appId": "zofit",
              "version": "4.1.0",
              "channel": "debug",
              "downloadUrl": "https://zapi.zit.io.vn/ota/zofit/zOfit_QS_Pro_Setup_4.1.0.exe",
              "sha256": "{{hex}}",
              "releaseNotes": "Debug update"
            }
            """;

            var res = await UpdateCheckService.CheckForUpdateAsync(
                new UpdateCheckRequest { Channel = "debug" },
                "4.0.0",
                DistributionProfile.CommercialOptIn,
                new StubJsonHandler(manifestJson));

            Assert.True(res.OtaEnabled);
            Assert.True(res.UpdateAvailable);
            Assert.Equal("4.1.0", res.LatestVersion);
            Assert.Equal("debug", res.Channel);
            Assert.True(UpdateCheckService.VerifyFileSha256(tmp, res.Sha256));
            Assert.False(UpdateCheckService.VerifyFileSha256(tmp, new string('0', 64)));
        }
        finally
        {
            if (File.Exists(tmp)) File.Delete(tmp);
        }
    }
}
