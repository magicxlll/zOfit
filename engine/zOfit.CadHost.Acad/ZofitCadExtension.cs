using System;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using ZOfit.Cad.Core;
using AcadApp = Autodesk.AutoCAD.ApplicationServices.Application;

[assembly: ExtensionApplication(typeof(ZOfit.CadHost.Acad.ZofitCadExtension))]
[assembly: CommandClass(typeof(ZOfit.CadHost.Acad.ZofitCadCommands))]

namespace ZOfit.CadHost.Acad;

public sealed class ZofitCadExtension : IExtensionApplication
{
    internal static UiThreadDispatcher? Dispatcher { get; private set; }
    internal static CadTcpServer? Server { get; private set; }

    public void Initialize()
    {
        try
        {
            Dispatcher = new UiThreadDispatcher();
            var adapter = new AutoCadHostAdapter();
            var registry = new ActionRegistry(adapter);
            Server = new CadTcpServer(registry, fn => Dispatcher.Invoke(fn));

            int port = CadTcpServer.DefaultPort;
            string? envPort = Environment.GetEnvironmentVariable("ZOFIT_CAD_PORT");
            if (int.TryParse(envPort, out int parsed) && parsed > 0 && parsed < 65536)
                port = parsed;

            int startedPort = Server.Start(port);
            WriteMsg($"\n[zOfit] Independent CAD MCP Host active on 127.0.0.1:{startedPort} (AutoCAD {adapter.HostVersion}).\n");
        }
        catch (System.Exception ex)
        {
            WriteMsg($"\n[zOfit][WARN] Could not start TCP Bridge automatically: {ex.Message}\n");
        }
    }

    public void Terminate()
    {
        Server?.Stop();
        Server?.Dispose();
        Server = null;
        Dispatcher?.Dispose();
        Dispatcher = null;
    }

    internal static int RestartOnPort(int port)
    {
        Server?.Stop();
        Server?.Dispose();
        Dispatcher ??= new UiThreadDispatcher();
        var registry = new ActionRegistry(new AutoCadHostAdapter());
        Server = new CadTcpServer(registry, fn => Dispatcher.Invoke(fn));
        return Server.Start(port);
    }

    internal static void WriteMsg(string msg)
    {
        try
        {
            AcadApp.DocumentManager.MdiActiveDocument?.Editor.WriteMessage(msg);
        }
        catch { }
    }
}

public sealed class ZofitCadCommands
{
    [CommandMethod("ZOFITMCP_STATUS")]
    public void Status()
    {
        var srv = ZofitCadExtension.Server;
        string state = srv != null && srv.IsRunning
            ? $"RUNNING on 127.0.0.1:{srv.Port}"
            : "STOPPED";
        ZofitCadExtension.WriteMsg($"\n[zOfit] CAD MCP Host Status: {state}\n");
    }

    [CommandMethod("ZOFITMCP_START")]
    public void StartServer()
    {
        if (ZofitCadExtension.Server == null)
        {
            new ZofitCadExtension().Initialize();
            return;
        }
        if (!ZofitCadExtension.Server.IsRunning)
        {
            int p = ZofitCadExtension.Server.Start(CadTcpServer.DefaultPort);
            ZofitCadExtension.WriteMsg($"\n[zOfit] CAD MCP Host started on 127.0.0.1:{p}.\n");
        }
        else
        {
            ZofitCadExtension.WriteMsg($"\n[zOfit] CAD MCP Host already running on 127.0.0.1:{ZofitCadExtension.Server.Port}.\n");
        }
    }

    [CommandMethod("ZOFITMCP_STOP")]
    public void StopServer()
    {
        ZofitCadExtension.Server?.Stop();
        ZofitCadExtension.WriteMsg("\n[zOfit] CAD MCP Host stopped.\n");
    }

    [CommandMethod("ZOFITMCP_PORT")]
    public void SwitchPort()
    {
        var doc = AcadApp.DocumentManager.MdiActiveDocument;
        if (doc == null) return;
        var ed = doc.Editor;
        var opts = new PromptIntegerOptions("\nNhap cong TCP cho zOfit CAD Host (mac dinh 9879, hoac 9877): ")
        {
            DefaultValue = CadTcpServer.DefaultPort,
            LowerLimit = 1024,
            UpperLimit = 65535
        };
        var res = ed.GetInteger(opts);
        if (res.Status != PromptStatus.OK) return;

        int p = ZofitCadExtension.RestartOnPort(res.Value);
        ed.WriteMessage($"\n[zOfit] CAD MCP Host restarted on 127.0.0.1:{p}.\n");
    }
}
