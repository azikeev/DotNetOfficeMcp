using Microsoft.Extensions.DependencyInjection;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Excel;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure;

public static class OfficeServiceCollectionExtensions
{
    /// <summary>
    /// Registers the Office infrastructure. Singletons are disposed by the host on shutdown
    /// in reverse registration order, so ExcelAppManager releases COM before ComDispatcher stops.
    /// </summary>
    public static IServiceCollection AddOfficeInfrastructure(this IServiceCollection services)
    {
        services.AddSingleton<ComDispatcher>();
        services.AddSingleton<ExcelAppManager>();
        services.AddSingleton(PathGuard.FromEnvironment());
        services.AddSingleton<OpenXmlWorkbookService>();
        services.AddSingleton<ExcelLiveService>();
        return services;
    }
}
