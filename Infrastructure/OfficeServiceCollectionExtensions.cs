using Microsoft.Extensions.DependencyInjection;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Excel;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using OfficeDotNetMCP.Infrastructure.Word;

namespace OfficeDotNetMCP.Infrastructure;

public static class OfficeServiceCollectionExtensions
{
    /// <summary>
    /// Registers the Office infrastructure. Singletons are disposed by the host on shutdown
    /// in reverse registration order, so ExcelAppManager releases COM before ComDispatcher stops.
    /// </summary>
    public static IServiceCollection AddOfficeInfrastructure(this IServiceCollection services)
        => services.AddOfficeInfrastructure(["excel"]);

    /// <summary>
    /// Registers infrastructure only for the enabled apps, so a server without Excel
    /// never starts the COM dispatcher thread.
    /// </summary>
    public static IServiceCollection AddOfficeInfrastructure(this IServiceCollection services, IReadOnlyCollection<string> apps)
    {
        services.AddSingleton(PathGuard.FromEnvironment());
        if (apps.Contains("excel") || apps.Contains("word"))
        {
            services.AddSingleton<ComDispatcher>();
        }
        if (apps.Contains("excel"))
        {
            services.AddSingleton<ExcelAppManager>();
            services.AddSingleton<OpenXmlWorkbookService>();
            services.AddSingleton<ExcelLiveService>();
        }
        if (apps.Contains("word"))
        {
            services.AddSingleton<WordAppManager>();
            services.AddSingleton<OpenXmlDocumentService>();
            services.AddSingleton<WordLiveService>();
        }
        return services;
    }
}
