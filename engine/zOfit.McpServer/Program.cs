using ZOfit.Engine.Mcp;

namespace ZOfit.McpServer;

public static class Program
{
    public static Task<int> Main() => McpProtocolRouter.RunStdioLoopAsync();
}
