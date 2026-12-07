using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging;
using OfficeDotNetMCP.Infrastructure.Com;
using ExcelApplication = Microsoft.Office.Interop.Excel.Application;

namespace OfficeDotNetMCP.Infrastructure.Office;

/// <summary>
/// Lifecycle manager for the Excel application: attaches to a running instance via the ROT
/// or launches a new one, and releases COM references on shutdown. A user's own Excel
/// instance is never quit; an instance we launched is quit only if it has no open workbooks.
/// All COM access happens on <see cref="ComDispatcher"/>.
/// </summary>
public sealed class ExcelAppManager(ComDispatcher com, ILogger<ExcelAppManager> logger) : IDisposable
{
    // Excel registers its ROT moniker by class CLSID ("!{00024500-...}"), not by ProgID name.
    // Note: typeof(Application).GUID is the interface IID, not the class CLSID - resolve via ProgID.
    private static readonly Lazy<string?> ExcelClassMoniker = new(() =>
        Type.GetTypeFromProgID("Excel.Application") is { } type ? $"{{{type.GUID}}}" : null);

    private ExcelApplication? _app;
    private bool _launchedByUs;

    public static bool IsExcelInstalled => Type.GetTypeFromProgID("Excel.Application") is not null;

    /// <summary>Returns the already-running Excel (or the one we manage), without launching.</summary>
    public Task<ExcelApplication?> TryGetRunningApplicationAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(TryGetRunningApplication, cancellationToken);

    /// <summary>Returns the running Excel or launches a new visible instance.</summary>
    public Task<ExcelApplication> GetOrCreateApplicationAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(GetOrCreateApplication, cancellationToken);

    internal ExcelApplication? TryGetRunningApplication()
    {
        if (_app is not null)
        {
            return _app;
        }

        if (!RunningObjectTable.TryGetObject(IsExcelMoniker, out var obj))
        {
            return null;
        }

        try
        {
            _app = (ExcelApplication)obj;
            _launchedByUs = false;
            logger.LogInformation("Attached to a running Excel instance.");
            return _app;
        }
        catch (InvalidCastException)
        {
            ComRelease.Release(obj);
            return null;
        }
    }

    private static bool IsExcelMoniker(string displayName) =>
        displayName.EndsWith("Excel.Application", StringComparison.OrdinalIgnoreCase) ||
        (ExcelClassMoniker.Value is { } moniker && displayName.Contains(moniker, StringComparison.OrdinalIgnoreCase));

    internal ExcelApplication GetOrCreateApplication()
    {
        if (TryGetRunningApplication() is { } running)
        {
            return running;
        }

        var type = Type.GetTypeFromProgID("Excel.Application") ?? throw OfficeMcpException.ExcelNotInstalled();

        ExcelApplication app;
        try
        {
            app = (ExcelApplication)Activator.CreateInstance(type)!;
        }
        catch (COMException ex)
        {
            throw OfficeMcpException.ExcelLaunchFailed(ex);
        }

        _app = app;
        _launchedByUs = true;
        app.Visible = true; // Live mode: changes must be visible to the user.
        logger.LogInformation("Launched a new Excel instance.");
        return app;
    }

    public void Dispose()
    {
        if (_app is null)
        {
            return;
        }

        try
        {
            com.Invoke(() =>
            {
                var app = _app!;
                _app = null;
                try
                {
                    if (_launchedByUs)
                    {
                        var workbooks = app.Workbooks;
                        try
                        {
                            if (workbooks.Count == 0)
                            {
                                app.Quit();
                            }
                            else
                            {
                                logger.LogWarning(
                                    "Leaving the launched Excel running: {Count} workbook(s) still open.",
                                    workbooks.Count);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(workbooks);
                        }
                    }
                }
                finally
                {
                    // One decrement per acquisition: the RCW is shared per COM identity, so
                    // FinalReleaseComObject here would invalidate references held by other owners.
                    Marshal.ReleaseComObject(app);
                }
            });
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "Failed to release the Excel application cleanly.");
        }
    }
}
