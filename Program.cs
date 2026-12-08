using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using OfficeDotNetMCP.Infrastructure;
using OfficeDotNetMCP.Tools;

var builder = Host.CreateApplicationBuilder(args);

// stdout is reserved for JSON-RPC (stdio transport); all logs must go to stderr.
builder.Logging.AddConsole(options => options.LogToStandardErrorThreshold = LogLevel.Trace);

// One exe can serve several Office apps as separate MCP servers: --apps selects
// which tool groups are registered (e.g. one mcp.json entry per app). Default: excel.
string[] knownApps = ["excel"];
var apps = (builder.Configuration["apps"] ?? "excel")
    .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
    .Select(a => a.ToLowerInvariant())
    .Distinct()
    .ToArray();
var unknownApps = apps.Except(knownApps).ToArray();
if (apps.Length == 0 || unknownApps.Length > 0)
{
    await Console.Error.WriteLineAsync(
        $"Invalid --apps value '{builder.Configuration["apps"]}'. Supported apps: {string.Join(", ", knownApps)}.");
    return 1;
}

var mcp = builder.Services
    .AddMcpServer(options =>
    {
        options.ServerInfo = new() { Name = "office-dotnet-mcp", Version = "0.1.0" };
    })
    .WithStdioServerTransport()
    // IEnumerable<Type> overload: a bare typeof() argument binds to the generic
    // instance overload WithTools<T>(T instance) and silently registers nothing.
    .WithTools([typeof(ServerTools)]);

foreach (var app in apps)
{
    switch (app)
    {
        case "excel":
            mcp.WithTools<ExcelFileTools>().WithTools<ExcelLiveTools>();
            break;
    }
}

builder.Services.AddOfficeInfrastructure(apps);

await Console.Error.WriteLineAsync($"office-dotnet-mcp starting; apps: {string.Join(", ", apps)}");
await builder.Build().RunAsync();
return 0;
