namespace ZOfit.Engine.Distribution;

/// <summary>
/// Controls whether cloud OTA updates and online ZAPP-ACT v2.0 activation are enabled.
/// Internal site builds default strictly to <see cref="OfflineOnly"/> (zero outbound network calls).
/// Commercial builds opt in via <c>-p:ZofitDistributionProfile=CommercialOptIn</c>.
/// </summary>
public enum DistributionProfile
{
    OfflineOnly = 0,
    CommercialOptIn = 1
}

public static class ZofitDistributionConfig
{
    public const string AppId = "zofit";
    public const string DefaultApiBaseUrl = "https://zapi.zit.io.vn";
    public const string DebugManifestUrl = "https://zapi.zit.io.vn/ota/zofit/version-debug.json";
    public const string ReleaseManifestUrl = "https://zapi.zit.io.vn/ota/zofit/version.json";
    public const int MaxOfflineLeaseHours = 36;

    public static DistributionProfile CurrentProfile =>
#if ZOFIT_COMMERCIAL_OPTIN
        DistributionProfile.CommercialOptIn;
#else
        DistributionProfile.OfflineOnly;
#endif
}
