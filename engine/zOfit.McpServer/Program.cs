using System.Text;

namespace ZOfit.McpServer;

public static class Program
{
    public static async Task<int> Main()
    {
        Console.InputEncoding = Encoding.UTF8;
        Console.OutputEncoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

        var router = new McpProtocolRouter();
        string? line;
        while ((line = await Console.In.ReadLineAsync().ConfigureAwait(false)) != null)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            try
            {
                string? reply = await router.HandleLineAsync(line).ConfigureAwait(false);
                if (!string.IsNullOrEmpty(reply))
                {
                    await Console.Out.WriteLineAsync(reply).ConfigureAwait(false);
                    await Console.Out.FlushAsync().ConfigureAwait(false);
                }
            }
            catch (Exception ex)
            {
                await Console.Error.WriteLineAsync($"[zofit-mcp][ERR] {ex.Message}").ConfigureAwait(false);
            }
        }
        return 0;
    }
}
