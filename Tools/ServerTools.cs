using System.ComponentModel;
using ModelContextProtocol.Server;

namespace OfficeDotNetMCP.Tools;

[McpServerToolType]
public static class ServerTools
{
    [McpServerTool(Name = "ping", ReadOnly = true, Idempotent = true)]
    [Description("Health check: returns 'pong' with the current UTC server time.")]
    public static string Ping() => $"pong {DateTime.UtcNow:O}";
}
