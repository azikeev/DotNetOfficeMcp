using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using OfficeDotNetMCP.Infrastructure;
using OfficeDotNetMCP.Tools;

// Content root = exe directory, so appsettings.json next to the server is picked up
// regardless of the working directory the MCP client launches it from.
var builder = Host.CreateApplicationBuilder(new HostApplicationBuilderSettings
{
    Args = args,
    ContentRootPath = AppContext.BaseDirectory,
});

// stdout is reserved for JSON-RPC (stdio transport); all logs must go to stderr.
builder.Logging.AddConsole(options => options.LogToStandardErrorThreshold = LogLevel.Trace);

// One exe can serve several Office apps as separate MCP servers: --apps selects
// which tool groups are registered (e.g. one mcp.json entry per app). Default: excel.
string[] knownApps = ["excel", "word"];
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

// Tool-level configuration: 'tools' (allow) and 'exclude-tools' (deny) accept
// comma-separated case-insensitive patterns with '*' wildcards, e.g. "excel_file_*,ping".
// Sources: --tools/--exclude-tools args, DOTNET_ env vars, appsettings.json next to the exe.
var toolFilter = new McpToolFilter(
    builder.Configuration["tools"],
    builder.Configuration["exclude-tools"] ?? builder.Configuration["excludeTools"]);

var mcp = builder.Services
    .AddMcpServer(options =>
    {
        options.ServerInfo = new() { Name = "office-dotnet-mcp", Version = "0.1.0" };
    })
    .WithStdioServerTransport();

var toolCount = mcp.WithFilteredTools(typeof(ServerTools), toolFilter);
foreach (var app in apps)
{
    switch (app)
    {
        case "excel":
            toolCount += mcp.WithFilteredTools(typeof(ExcelFileTools), toolFilter);
            toolCount += mcp.WithFilteredTools(typeof(ExcelLiveTools), toolFilter);
            break;
        case "word":
            toolCount += mcp.WithFilteredTools(typeof(WordFileTools), toolFilter);
            toolCount += mcp.WithFilteredTools(typeof(WordLiveTools), toolFilter);
            break;
    }
}

builder.Services.AddOfficeInfrastructure(apps);

foreach (var pattern in toolFilter.UnusedPatterns)
{
    await Console.Error.WriteLineAsync($"Warning: tool pattern '{pattern}' matched no registered tool.");
}
if (toolCount == 0)
{
    await Console.Error.WriteLineAsync(
        "Tool configuration resulted in 0 tools; check 'tools'/'exclude-tools' (or --tools/--exclude-tools).");
    return 1;
}

await Console.Error.WriteLineAsync($"office-dotnet-mcp starting; apps: {string.Join(", ", apps)}; tools: {toolCount}");
await builder.Build().RunAsync();
return 0;
