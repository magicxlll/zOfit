using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace ZOfit.Cad.Core;

/// <summary>
/// Loopback TCP JSON-RPC server running inside AutoCAD/ZWCAD (default port 9879)
/// or standalone in tests. Dispatches requests onto the CAD UI thread via <c>mainThreadInvoker</c>.
/// </summary>
public sealed class CadTcpServer : IDisposable
{
    public const int DefaultPort = 9879;

    private readonly ActionRegistry _registry;
    private readonly Func<Func<object?>, object?> _mainThreadInvoker;
    private TcpListener? _listener;
    private CancellationTokenSource? _cts;
    private Task? _acceptLoop;

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase
    };

    public int Port { get; private set; }
    public bool IsRunning { get; private set; }

    public CadTcpServer(ActionRegistry registry, Func<Func<object?>, object?>? mainThreadInvoker = null)
    {
        _registry = registry ?? throw new ArgumentNullException(nameof(registry));
        _mainThreadInvoker = mainThreadInvoker ?? (fn => fn());
    }

    public int Start(int port = DefaultPort)
    {
        if (IsRunning) return Port;

        _cts = new CancellationTokenSource();
        _listener = new TcpListener(IPAddress.Loopback, port);
        _listener.Start();
        Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
        IsRunning = true;

        _acceptLoop = Task.Run(() => AcceptLoopAsync(_listener, _cts.Token));
        return Port;
    }

    public void Stop()
    {
        if (!IsRunning) return;
        IsRunning = false;
        try { _cts?.Cancel(); } catch { }
        try { _listener?.Stop(); } catch { }
        try { _acceptLoop?.Wait(500); } catch { }
        _cts?.Dispose();
        _cts = null;
        _listener = null;
    }

    private async Task AcceptLoopAsync(TcpListener listener, CancellationToken ct)
    {
        using (ct.Register(() => { try { listener.Stop(); } catch { } }))
        {
            while (!ct.IsCancellationRequested)
            {
                TcpClient client;
                try
                {
                    client = await listener.AcceptTcpClientAsync().ConfigureAwait(false);
                }
                catch
                {
                    break;
                }

                _ = Task.Run(() => HandleClientAsync(client, ct), ct);
            }
        }
    }

    private async Task HandleClientAsync(TcpClient client, CancellationToken ct)
    {
        using (client)
        using (var stream = client.GetStream())
        {
            var sb = new StringBuilder();
            byte[] buf = new byte[8192];
            while (!ct.IsCancellationRequested)
            {
                int read;
                try
                {
                    read = await stream.ReadAsync(buf, 0, buf.Length, ct).ConfigureAwait(false);
                }
                catch
                {
                    break;
                }

                if (read == 0) break;
                string chunk = Encoding.UTF8.GetString(buf, 0, read);
                sb.Append(chunk);
                if (chunk.IndexOf('\n') >= 0) break;
            }

            string raw = sb.ToString().Trim();
            if (string.IsNullOrEmpty(raw)) return;

            string responseJson = ProcessJsonRequest(raw);
            byte[] outBytes = Encoding.UTF8.GetBytes(responseJson + "\n");
            await stream.WriteAsync(outBytes, 0, outBytes.Length, ct).ConfigureAwait(false);
        }
    }

    public string ProcessJsonRequest(string rawJson)
    {
        long id = 0;
        try
        {
            var req = JsonSerializer.Deserialize<CadRpcRequest>(rawJson, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            });
            if (req == null || string.IsNullOrWhiteSpace(req.Method))
                return JsonSerializer.Serialize(new { id, error = "Invalid JSON-RPC request: missing method." }, JsonOpts);

            id = req.Id;
            object? result = _mainThreadInvoker(() => _registry.DispatchRpc(req.Method, req.Params, Port));
            return JsonSerializer.Serialize(new { id, result }, JsonOpts);
        }
        catch (Exception ex)
        {
            return JsonSerializer.Serialize(new { id, error = ex.Message }, JsonOpts);
        }
    }

    public void Dispose() => Stop();
}
