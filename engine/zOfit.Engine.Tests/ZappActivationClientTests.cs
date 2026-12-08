using System.Security.Cryptography;
using System.Text;
using Xunit;
using ZOfit.Engine.Distribution;

namespace ZOfit.Engine.Tests;

public class ZappActivationClientTests
{
    private static byte[] BuildSyntheticDer(byte[] r, byte[] s)
    {
        int seqLen = 2 + r.Length + 2 + s.Length;
        var list = new List<byte> { 0x30, (byte)seqLen, 0x02, (byte)r.Length };
        list.AddRange(r);
        list.Add(0x02);
        list.Add((byte)s.Length);
        list.AddRange(s);
        return list.ToArray();
    }

    [Fact]
    public void DerToP1363_Normalizes_33Byte_And_31Byte_Integers_To_Exact_64Bytes()
    {
        // 33-byte r (0x00 sign pad + 0x85 high bit) + 33-byte s (0x00 sign pad + 0x9F high bit)
        byte[] r33 = new byte[33];
        r33[0] = 0x00;
        r33[1] = 0x85;
        r33[32] = 0x11;

        byte[] s33 = new byte[33];
        s33[0] = 0x00;
        s33[1] = 0x9F;
        s33[32] = 0x22;

        byte[] p1 = ZappActivationClient.DerToP1363(BuildSyntheticDer(r33, s33));
        Assert.Equal(64, p1.Length);
        Assert.Equal(0x85, p1[0]);
        Assert.Equal(0x11, p1[31]);
        Assert.Equal(0x9F, p1[32]);
        Assert.Equal(0x22, p1[63]);

        // 31-byte r (leading zero stripped in DER) + 32-byte s
        byte[] r31 = new byte[31];
        r31[0] = 0x7A;
        r31[30] = 0x33;

        byte[] s32 = new byte[32];
        s32[0] = 0x44;
        s32[31] = 0x55;

        byte[] p2 = ZappActivationClient.DerToP1363(BuildSyntheticDer(r31, s32));
        Assert.Equal(64, p2.Length);
        Assert.Equal(0x00, p2[0]);
        Assert.Equal(0x7A, p2[1]);
        Assert.Equal(0x33, p2[31]);
        Assert.Equal(0x44, p2[32]);
        Assert.Equal(0x55, p2[63]);

        // Malformed DER throws CryptographicException
        Assert.Throws<CryptographicException>(() => ZappActivationClient.DerToP1363(new byte[] { 0x31, 0x04, 0x02, 0x01, 0x01 }));
    }

    [Fact]
    public void WindowsCng_P256_Sign_And_OfflineVoucher_Verify_P1363()
    {
        string testKeyName = $"zOfit_Test_P256_{Guid.NewGuid():N}";
        using var cngKey = ZappActivationClient.OpenOrCreateHardwareKey(testKeyName);
        try
        {
            byte[] msg = Encoding.UTF8.GetBytes("{\"app\":\"zofit\",\"machine\":\"test\"}");
            byte[] derSig = cngKey.SignData(msg, HashAlgorithmName.SHA256, DSASignatureFormat.Rfc3279DerSequence);
            byte[] p1363 = ZappActivationClient.DerToP1363(derSig);
            Assert.Equal(64, p1363.Length);

            byte[] spki = cngKey.ExportSubjectPublicKeyInfo();
            Assert.True(ZappActivationClient.VerifyOfflineVoucher(msg, p1363, spki));

            byte[] tampered = Encoding.UTF8.GetBytes("{\"app\":\"zofit\",\"machine\":\"evil\"}");
            Assert.False(ZappActivationClient.VerifyOfflineVoucher(tampered, p1363, spki));
        }
        finally
        {
            cngKey.Key.Delete();
        }
    }

    [Fact]
    public void Dpapi_Protect_And_Unprotect_Roundtrips_Cleanly()
    {
        byte[] secret = Encoding.UTF8.GetBytes("zofit-lease-token-2026");
        byte[] protectedBytes = ZappActivationClient.ProtectBytes(secret);
        Assert.NotEqual(secret, protectedBytes);

        byte[] decrypted = ZappActivationClient.UnprotectBytes(protectedBytes);
        Assert.Equal(secret, decrypted);
    }

    [Fact]
    public void OfflineLease_Enforces_Max_36_Hours()
    {
        var issued = new DateTimeOffset(2026, 12, 8, 0, 0, 0, TimeSpan.Zero);
        Assert.True(ZappActivationClient.ValidateOfflineLease(issued, issued.AddHours(35)));
        Assert.True(ZappActivationClient.ValidateOfflineLease(issued, issued.AddHours(36)));
        Assert.False(ZappActivationClient.ValidateOfflineLease(issued, issued.AddHours(37)));
        Assert.False(ZappActivationClient.ValidateOfflineLease(issued, issued.AddHours(40), maxHours: 72));
    }

    [Fact]
    public void OfflineOnly_Status_Requires_No_Activation()
    {
        var st = ZappActivationClient.GetStatus(DistributionProfile.OfflineOnly);
        Assert.Equal("OfflineUnrestricted", st.State);
        Assert.False(st.RequiresActivation);
        Assert.Equal("zofit", st.AppId);
    }
}
