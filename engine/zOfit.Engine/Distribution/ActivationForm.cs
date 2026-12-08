using System.Runtime.InteropServices;

namespace ZOfit.Engine.Distribution;

public sealed class ActivationForm : Form
{
    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    public ActivationForm(ActivationStatusDto status)
    {
        Text = $"zOfit QS Pro — Kích hoạt ({status.Profile})";
        Width = 540;
        Height = 290;
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        TopMost = true;

        var lblHeader = new Label
        {
            Left = 20,
            Top = 18,
            Width = 480,
            Height = 28,
            Font = new Font("Segoe UI", 11F, FontStyle.Bold),
            Text = $"Trạng thái: {status.State} ({status.Profile})"
        };

        var txtInfo = new TextBox
        {
            Left = 20,
            Top = 56,
            Width = 480,
            Height = 125,
            Multiline = true,
            ReadOnly = true,
            Text = $"App ID: {status.AppId}{Environment.NewLine}" +
                   $"API Server: {status.ApiBaseUrl}{Environment.NewLine}" +
                   $"Offline Lease Cap: {status.MaxOfflineLeaseHours}h{Environment.NewLine}" +
                   $"Hardware CNG P-256 Ready: {status.HardwareKeyReady}{Environment.NewLine}" +
                   $"Chi tiết: {status.Message}"
        };

        var btnClose = new Button
        {
            Text = "Đóng",
            Left = 400,
            Top = 198,
            Width = 100,
            Height = 32,
            DialogResult = DialogResult.OK
        };

        Controls.AddRange(new Control[] { lblHeader, txtInfo, btnClose });
        AcceptButton = btnClose;

        Load += (_, _) =>
        {
            ShowWindow(Handle, 5); // SW_SHOW guard when launched hidden from Excel COM/VBA
            Activate();
        };
    }
}
