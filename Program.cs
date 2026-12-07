using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using OfficeDotNetMCP.Infrastructure;

var builder = Host.CreateApplicationBuilder(args);

// stdout is reserved for JSON-RPC (stdio transport); all logs must go to stderr.
builder.Logging.AddConsole(options => options.LogToStandardErrorThreshold = LogLevel.Trace);

builder.Services
    .AddMcpServer(options =>
    {
        options.ServerInfo = new() { Name = "office-dotnet-mcp", Version = "0.1.0" };
    })
    .WithStdioServerTransport()
    .WithToolsFromAssembly();

builder.Services.AddOfficeInfrastructure();

await builder.Build().RunAsync();
