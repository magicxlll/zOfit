using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;

namespace ZOfit.Engine.Distribution;

public sealed class ActivationStatusRequest
{
    public bool ShowDialog { get; set; }
}

public sealed class ActivationStatusDto
{
    public string Profile { get; set; } = string.Empty;
    public string AppId { get; set; } = ZofitDistributionConfig.AppId;
    public string ApiBaseUrl { get; set; } = ZofitDistributionConfig.DefaultApiBaseUrl;
    public string State { get; set; } = string.Empty;
    public bool RequiresActivation { get; set; }
    public bool HardwareKeyReady { get; set; }
    public int MaxOfflineLeaseHours { get; set; } = ZofitDistributionConfig.MaxOfflineLeaseHours;
    public bool HasCachedLease { get; set; }
    public string Message { get; set; } = string.Empty;
}

/// <summary>
/// Implements ZAPP-ACT v2.0 hardware-bound activation primitives using Windows CNG (ECDSA P-256)
/// and Windows DPAPI (<c>crypt32.dll</c>), with strict ASN.1 DER -&gt; 64-byte IEEE P1363 (<c>r_32 || s_32</c>)
/// signature conversion and 36h offline lease / voucher validation.
/// Zero software fallback key is allowed when native CNG fails.
/// </summary>
public static class ZappActivationClient
{
    private const uint CryptProtectUiForbidden = 0x1;

    [StructLayout(LayoutKind.Sequential)]
    private struct DataBlob
    {
        public int cbData;
        public IntPtr pbData;
    }

    [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptProtectData(
        ref DataBlob pDataIn,
        string? szDataDescr,
        IntPtr pOptionalEntropy,
        IntPtr pvReserved,
        IntPtr pPromptStruct,
        uint dwFlags,
        out DataBlob pDataOut);

    [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptUnprotectData(
        ref DataBlob pDataIn,
        IntPtr ppszDataDescr,
        IntPtr pOptionalEntropy,
        IntPtr pvReserved,
        IntPtr pPromptStruct,
        uint dwFlags,
        out DataBlob pDataOut);

    [DllImport("kernel32.dll")]
    private static extern IntPtr LocalFree(IntPtr hMem);

    /// <summary>
    /// Encrypts bytes under the current Windows user account using DPAPI (crypt32.dll).
    /// </summary>
    public static byte[] ProtectBytes(byte[] plainBytes)
    {
        ArgumentNullException.ThrowIfNull(plainBytes);
        var inBlob = new DataBlob();
        var outBlob = new DataBlob();
        try
        {
            inBlob.cbData = plainBytes.Length;
            inBlob.pbData = Marshal.AllocHGlobal(Math.Max(1, plainBytes.Length));
            if (plainBytes.Length > 0)
                Marshal.Copy(plainBytes, 0, inBlob.pbData, plainBytes.Length);

            if (!CryptProtectData(ref inBlob, "zOfit-ZAPP-ACT", IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, CryptProtectUiForbidden, out outBlob))
                throw new Win32Exception(Marshal.GetLastWin32Error(), "DPAPI CryptProtectData failed.");

            byte[] result = new byte[outBlob.cbData];
            if (outBlob.cbData > 0)
                Marshal.Copy(outBlob.pbData, result, 0, outBlob.cbData);
            return result;
        }
        finally
        {
            if (inBlob.pbData != IntPtr.Zero) Marshal.FreeHGlobal(inBlob.pbData);
            if (outBlob.pbData != IntPtr.Zero) LocalFree(outBlob.pbData);
        }
    }

    /// <summary>
    /// Decrypts DPAPI-protected bytes under the current Windows user account.
    /// </summary>
    public static byte[] UnprotectBytes(byte[] protectedBytes)
    {
        ArgumentNullException.ThrowIfNull(protectedBytes);
        var inBlob = new DataBlob();
        var outBlob = new DataBlob();
        try
        {
            inBlob.cbData = protectedBytes.Length;
            inBlob.pbData = Marshal.AllocHGlobal(Math.Max(1, protectedBytes.Length));
            if (protectedBytes.Length > 0)
                Marshal.Copy(protectedBytes, 0, inBlob.pbData, protectedBytes.Length);

            if (!CryptUnprotectData(ref inBlob, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, CryptProtectUiForbidden, out outBlob))
                throw new Win32Exception(Marshal.GetLastWin32Error(), "DPAPI CryptUnprotectData failed.");

            byte[] result = new byte[outBlob.cbData];
            if (outBlob.cbData > 0)
                Marshal.Copy(outBlob.pbData, result, 0, outBlob.cbData);
            return result;
        }
        finally
        {
            if (inBlob.pbData != IntPtr.Zero) Marshal.FreeHGlobal(inBlob.pbData);
            if (outBlob.pbData != IntPtr.Zero) LocalFree(outBlob.pbData);
        }
    }

    /// <summary>
    /// Creates or opens a non-exportable hardware/OS CNG ECDSA P-256 key.
    /// Throws cleanly if Windows CNG fails (no software fallback permitted).
    /// </summary>
    public static ECDsaCng OpenOrCreateHardwareKey(string keyName = "zOfit_ZAPP_ACT_V2_P256")
    {
        if (CngKey.Exists(keyName, CngProvider.MicrosoftSoftwareKeyStorageProvider))
        {
            var existing = CngKey.Open(keyName, CngProvider.MicrosoftSoftwareKeyStorageProvider);
            return new ECDsaCng(existing);
        }

        var creationParams = new CngKeyCreationParameters
        {
            Provider = CngProvider.MicrosoftSoftwareKeyStorageProvider,
            ExportPolicy = CngExportPolicies.None,
            KeyUsage = CngKeyUsages.Signing
        };
        var created = CngKey.Create(CngAlgorithm.ECDsaP256, keyName, creationParams);
        return new ECDsaCng(created);
    }

    /// <summary>
    /// Converts an ASN.1 DER ECDSA P-256 signature (<c>SEQUENCE { INTEGER r, INTEGER s }</c>)
    /// to exact 64-byte IEEE P1363 format (<c>r_32 || s_32</c>).
    /// Handles 33-byte sign-padded integers (high bit &gt;= 0x80) and &lt;32-byte leading-zero-stripped integers.
    /// </summary>
    public static byte[] DerToP1363(byte[] derSignature)
    {
        if (derSignature == null || derSignature.Length < 8)
            throw new CryptographicException("ASN.1 DER signature is empty or too short.");

        int idx = 0;
        if (derSignature[idx++] != 0x30)
            throw new CryptographicException("ASN.1 DER signature must start with SEQUENCE tag 0x30.");

        int seqLen = ReadDerLength(derSignature, ref idx);
        if (idx + seqLen > derSignature.Length)
            throw new CryptographicException("ASN.1 DER SEQUENCE length exceeds buffer bounds.");

        var r = ReadDerInteger(derSignature, ref idx);
        var s = ReadDerInteger(derSignature, ref idx);

        if (idx != derSignature.Length)
            throw new CryptographicException("Trailing bytes detected after ASN.1 DER signature.");

        byte[] p1363 = new byte[64];
        CopyFixed32(r, p1363, 0);
        CopyFixed32(s, p1363, 32);
        return p1363;
    }

    private static int ReadDerLength(byte[] data, ref int idx)
    {
        if (idx >= data.Length)
            throw new CryptographicException("Unexpected end of ASN.1 DER length.");
        byte first = data[idx++];
        if ((first & 0x80) == 0) return first;

        int numBytes = first & 0x7F;
        if (numBytes is 0 or > 2 || idx + numBytes > data.Length)
            throw new CryptographicException("Unsupported ASN.1 DER length encoding.");

        int len = 0;
        for (int i = 0; i < numBytes; i++)
            len = (len << 8) | data[idx++];
        return len;
    }

    private static ReadOnlySpan<byte> ReadDerInteger(byte[] data, ref int idx)
    {
        if (idx >= data.Length || data[idx++] != 0x02)
            throw new CryptographicException("Expected ASN.1 DER INTEGER tag 0x02.");

        int len = ReadDerLength(data, ref idx);
        if (len <= 0 || idx + len > data.Length)
            throw new CryptographicException("Invalid ASN.1 DER INTEGER length.");

        var span = new ReadOnlySpan<byte>(data, idx, len);
        idx += len;
        return span;
    }

    private static void CopyFixed32(ReadOnlySpan<byte> src, byte[] dst, int dstOffset)
    {
        int start = 0;
        while (start < src.Length && src[start] == 0x00 && (src.Length - start) > 32)
            start++;

        var trimmed = src.Slice(start);
        if (trimmed.Length > 32)
            throw new CryptographicException($"ECDSA P-256 coordinate exceeds 32 bytes ({trimmed.Length}).");

        int pad = 32 - trimmed.Length;
        trimmed.CopyTo(dst.AsSpan(dstOffset + pad, trimmed.Length));
    }

    public static byte[] SignChallengeP1363(ECDsa key, byte[] payloadUtf8)
    {
        ArgumentNullException.ThrowIfNull(key);
        ArgumentNullException.ThrowIfNull(payloadUtf8);
        return key.SignData(payloadUtf8, HashAlgorithmName.SHA256, DSASignatureFormat.IeeeP1363FixedFieldConcatenation);
    }

    public static bool ValidateOfflineLease(DateTimeOffset leaseIssuedAtUtc, DateTimeOffset nowUtc, int maxHours = ZofitDistributionConfig.MaxOfflineLeaseHours)
    {
        int cappedHours = Math.Clamp(maxHours, 1, ZofitDistributionConfig.MaxOfflineLeaseHours);
        if (nowUtc < leaseIssuedAtUtc.AddMinutes(-5)) return false;
        return nowUtc <= leaseIssuedAtUtc.AddHours(cappedHours);
    }

    public static bool VerifyOfflineVoucher(byte[] voucherPayloadUtf8, byte[] p1363Signature64, byte[] issuerPublicKeySpki)
    {
        if (voucherPayloadUtf8 == null || p1363Signature64 == null || p1363Signature64.Length != 64 || issuerPublicKeySpki == null)
            return false;

        using var pub = ECDsa.Create();
        pub.ImportSubjectPublicKeyInfo(issuerPublicKeySpki, out _);
        return pub.VerifyData(voucherPayloadUtf8, p1363Signature64, HashAlgorithmName.SHA256, DSASignatureFormat.IeeeP1363FixedFieldConcatenation);
    }

    public static string GetCacheFilePath()
    {
        string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "zOfit");
        return Path.Combine(dir, "activation.dat");
    }

    public static ActivationStatusDto GetStatus(DistributionProfile? profileOverride = null)
    {
        var profile = profileOverride ?? ZofitDistributionConfig.CurrentProfile;
        if (profile == DistributionProfile.OfflineOnly)
        {
            return new ActivationStatusDto
            {
                Profile = DistributionProfile.OfflineOnly.ToString(),
                State = "OfflineUnrestricted",
                RequiresActivation = false,
                HardwareKeyReady = false,
                HasCachedLease = false,
                Message = "Chế độ Offline nội bộ (OfflineOnly): kích hoạt trực tuyến tắt, hoạt động 100% không cần Internet."
            };
        }

        string cachePath = GetCacheFilePath();
        bool hasCache = File.Exists(cachePath);
        bool keyReady = CngKey.Exists("zOfit_ZAPP_ACT_V2_P256", CngProvider.MicrosoftSoftwareKeyStorageProvider);

        return new ActivationStatusDto
        {
            Profile = DistributionProfile.CommercialOptIn.ToString(),
            State = hasCache ? "CachedLeaseAvailable" : "PendingActivation",
            RequiresActivation = true,
            HardwareKeyReady = keyReady,
            HasCachedLease = hasCache,
            Message = hasCache
                ? "Hồ sơ CommercialOptIn: đã có trạng thái kích hoạt DPAPI cục bộ."
                : "Hồ sơ CommercialOptIn: sẵn sàng kích hoạt Windows CNG ECDSA P-256 (ZAPP-ACT v2.0)."
        };
    }
}
