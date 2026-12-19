using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging;
using OfficeDotNetMCP.Infrastructure.Com;
using ExcelApplication = Microsoft.Office.Interop.Excel.Application;

namespace OfficeDotNetMCP.Infrastructure.Office;

/// <summary>
/// Lifecycle manager for the Excel application: attaches to a running instance via the ROT
/// or launches a new one, and releases COM references on shutdown. A user's own Excel
/// instance is never quit; an instance we launched is quit when its last workbook is closed
/// (and on shutdown if it has no open workbooks).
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
    private int _launchedPid;

    internal static int ResolveExitPid(int launchedPid, Func<int> readWindow)
    {
        if (launchedPid > 0) return launchedPid;
        try { return OfficeAppHealth.TryGetProcessId(readWindow()); }
        catch (Exception ex) when (ex is COMException or InvalidComObjectException) { return 0; }
    }

    internal int? GetOwnedProcessId()
    {
        if (!_launchedByUs || _app is null) return null;
        var pid = OfficeAppHealth.TryGetProcessId(_app.Hwnd);
        if (_launchedPid > 0 && pid != _launchedPid) return null;
        return pid > 0 ? pid : null;
    }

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
            var cached = Probe(_app);
            if (cached is AppLiveness.Alive)
            {
                return _app;
            }

            if (cached is AppLiveness.Busy)
            {
                // Alive but not pumping messages: keep the reference and say so, instead of
                // launching a second Excel behind the dialog the user left open.
                throw OfficeMcpException.Busy("Excel");
            }

            // The cached instance has exited (the user closed their own Excel) — drop the
            // stale reference instead of failing every call.
            logger.LogInformation("The cached Excel instance has exited; dropping the stale reference.");
            ComRelease.Release(_app);
            _app = null;
            _launchedByUs = false;
            _launchedPid = 0;
        }

        if (!RunningObjectTable.TryGetObject(IsExcelMoniker, out var obj))
        {
            return null;
        }

        try
        {
            var candidate = (ExcelApplication)obj;
            var liveness = Probe(candidate);
            if (liveness is AppLiveness.Alive)
            {
                _app = candidate;
                _launchedByUs = false;
                _launchedPid = 0;
                logger.LogInformation("Attached to a running Excel instance.");
                return _app;
            }

            ComRelease.Release(candidate);
            if (liveness is AppLiveness.Busy)
            {
                throw OfficeMcpException.Busy("Excel");
            }

            return null;
        }
        catch (InvalidCastException)
        {
            ComRelease.Release(obj);
            return null;
        }
    }

    private static AppLiveness Probe(ExcelApplication app)
    {
        try
        {
            _ = app.Name;
            return AppLiveness.Alive;
        }
        catch (Exception ex) when (OfficeAppHealth.IsDeadConnection(ex))
        {
            return AppLiveness.Dead;
        }
        catch (Exception ex) when (OfficeAppHealth.IsBusyConnection(ex))
        {
            return AppLiveness.Busy;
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
        _launchedPid = ResolveExitPid(0, () => app.Hwnd);
        logger.LogInformation("Launched a new Excel instance.");
        return app;
    }

    /// <summary>Quits the Excel we launched once its last workbook is closed; a user's own instance is left alone.</summary>
    public Task QuitIfIdleAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(QuitIfIdle, cancellationToken);

    internal void WarnCleanup(Exception ex) =>
        logger.LogWarning(ex, "Ошибка очистки после операции Excel.");

    internal void QuitIfIdle() => QuitIfIdleCore(disposing: false);

    private void QuitIfIdleCore(bool disposing)
    {
        if (_app is null || !_launchedByUs)
        {
            return;
        }

        var app = _app;
        var workbooks = app.Workbooks;
        int count;
        try
        {
            count = workbooks.Count;
        }
        finally
        {
            ComRelease.Release(workbooks);
        }

        if (count > 0)
        {
            if (disposing)
            {
                logger.LogWarning("Leaving the launched Excel running: {Count} workbook(s) still open.", count);
            }
            return;
        }

        var pid = ResolveExitPid(_launchedPid, () => app.Hwnd);
        _app = null;
        _launchedByUs = false;
        _launchedPid = 0;
        try
        {
            app.Quit();
        }
        finally
        {
            Marshal.ReleaseComObject(app);
        }

        // Excel stays alive after Quit while any external client holds a ROT reference, and
        // its moniker lingers until the process dies — wait so the next call never attaches
        // to the dying instance (which would keep it alive indefinitely).
        var start = System.Diagnostics.Stopwatch.GetTimestamp();
        OfficeAppHealth.WaitForExit(pid, logger);
        logger.LogDebug("Excel last close PID {Pid}, WaitForExit {ElapsedMs} ms",
            pid, System.Diagnostics.Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        logger.LogInformation("Quit the launched Excel instance after its last workbook was closed.");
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
                try
                {
                    QuitIfIdleCore(disposing: true);
                }
                finally
                {
                    // QuitIfIdleCore already releases a launched, idle instance.
                    // Otherwise release only our reference, leaving the user's Excel running.
                    if (_app is { } app)
                    {
                        _app = null;
                        _launchedByUs = false;
                        _launchedPid = 0;
                        Marshal.ReleaseComObject(app);
                    }
                }
            });
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "Failed to release the Excel application cleanly.");
        }
    }
}
