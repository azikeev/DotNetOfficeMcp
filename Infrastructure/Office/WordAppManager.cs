using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging;
using Microsoft.Office.Interop.Word;
using OfficeDotNetMCP.Infrastructure.Com;
using WordApplication = Microsoft.Office.Interop.Word.Application;
using WordDocument = Microsoft.Office.Interop.Word.Document;

namespace OfficeDotNetMCP.Infrastructure.Office;

/// <summary>
/// Lifecycle manager for the Word application: attaches to a running instance via the ROT
/// or launches a new one, and releases COM references on shutdown. A user's own Word
/// instance is never quit; an instance we launched is quit only if it has no open documents.
/// All COM access happens on <see cref="ComDispatcher"/>.
/// </summary>
public sealed class WordAppManager(ComDispatcher com, ILogger<WordAppManager> logger) : IDisposable
{
    // Like Excel, Word can register a class-CLSID moniker ("!{000209FF-...}"); resolve via
    // ProgID because typeof(Application).GUID is the interface IID, not the class CLSID.
    private static readonly Lazy<string?> WordClassMoniker = new(() =>
        Type.GetTypeFromProgID("Word.Application") is { } type ? $"{{{type.GUID}}}" : null);

    private WordApplication? _app;
    private bool _launchedByUs;
    private int _launchedPid;

    public static bool IsWordInstalled => Type.GetTypeFromProgID("Word.Application") is not null;

    /// <summary>Returns the already-running Word (or the one we manage), without launching.</summary>
    public Task<WordApplication?> TryGetRunningApplicationAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(TryGetRunningApplication, cancellationToken);

    /// <summary>Returns the running Word or launches a new visible instance.</summary>
    public Task<WordApplication> GetOrCreateApplicationAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(GetOrCreateApplication, cancellationToken);

    internal WordApplication? TryGetRunningApplication()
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
                // launching a second Word behind the dialog the user left open.
                throw OfficeMcpException.Busy("Word");
            }

            // The cached instance has exited (the user closed their own Word) — drop the
            // stale reference instead of failing every call.
            logger.LogInformation("The cached Word instance has exited; dropping the stale reference.");
            ComRelease.Release(_app);
            _app = null;
            _launchedByUs = false;
            _launchedPid = 0;
        }

        if (RunningObjectTable.TryGetObject(IsWordAppMoniker, out var obj))
        {
            try
            {
                var candidate = (WordApplication)obj;
                var liveness = Probe(candidate);
                if (liveness is AppLiveness.Alive)
                {
                    _app = candidate;
                    _launchedByUs = false;
                    logger.LogInformation("Attached to a running Word instance (application moniker).");
                    return _app;
                }

                ComRelease.Release(candidate);
                if (liveness is AppLiveness.Busy)
                {
                    throw OfficeMcpException.Busy("Word");
                }
            }
            catch (InvalidCastException)
            {
                ComRelease.Release(obj);
            }
        }

        // Word also registers each open document in the ROT by its full path; the moniker
        // yields a Document, from which the owning Application can be reached.
        if (RunningObjectTable.TryGetObject(IsWordDocumentMoniker, out var docObj))
        {
            if (docObj is WordDocument document)
            {
                try
                {
                    var candidate = document.Application;
                    var liveness = Probe(candidate);
                    if (liveness is AppLiveness.Alive)
                    {
                        _app = candidate;
                        _launchedByUs = false;
                        logger.LogInformation("Attached to a running Word instance (document moniker).");
                        return _app;
                    }

                    ComRelease.Release(candidate);
                    if (liveness is AppLiveness.Busy)
                    {
                        throw OfficeMcpException.Busy("Word");
                    }
                }
                catch (Exception ex) when (OfficeAppHealth.IsDeadConnection(ex))
                {
                    // The document died between the ROT lookup and the Application access.
                }
                finally
                {
                    ComRelease.Release(document);
                }
            }
            else
            {
                ComRelease.Release(docObj);
            }
        }

        return null;
    }

    private static AppLiveness Probe(WordApplication app)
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

    private static bool IsWordAppMoniker(string displayName) =>
        displayName.EndsWith("Word.Application", StringComparison.OrdinalIgnoreCase) ||
        (WordClassMoniker.Value is { } moniker && displayName.Contains(moniker, StringComparison.OrdinalIgnoreCase));

    private static bool IsWordDocumentMoniker(string displayName) =>
        displayName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
        displayName.EndsWith(".docm", StringComparison.OrdinalIgnoreCase) ||
        displayName.EndsWith(".doc", StringComparison.OrdinalIgnoreCase);

    internal WordApplication GetOrCreateApplication()
    {
        if (TryGetRunningApplication() is { } running)
        {
            return running;
        }

        var type = Type.GetTypeFromProgID("Word.Application") ?? throw OfficeMcpException.WordNotInstalled();
        var snapshot = OfficeAppHealth.SnapshotProcessIds("WINWORD");

        WordApplication app;
        try
        {
            app = (WordApplication)Activator.CreateInstance(type)!;
        }
        catch (COMException ex)
        {
            throw OfficeMcpException.WordLaunchFailed(ex);
        }

        _app = app;
        _launchedByUs = true;
        _launchedPid = OfficeAppHealth.FindNewProcessId("WINWORD", snapshot);
        app.Visible = true; // Live mode: changes must be visible to the user.
        logger.LogInformation("Launched a new Word instance.");
        return app;
    }

    /// <summary>Quits the Word we launched once its last document is closed; a user's own instance is left alone.</summary>
    public System.Threading.Tasks.Task QuitIfIdleAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(QuitIfIdle, cancellationToken);

    internal void WarnCleanup(Exception ex) =>
        logger.LogWarning(ex, "Ошибка очистки после закрытия документа Word.");

    internal void QuitIfIdle()
    {
        if (_app is null || !_launchedByUs)
        {
            return;
        }

        var app = _app;
        var documents = app.Documents;
        int count;
        try
        {
            count = documents.Count;
        }
        finally
        {
            ComRelease.Release(documents);
        }

        if (count > 0)
        {
            return;
        }

        _app = null;
        _launchedByUs = false;
        var pid = _launchedPid;
        _launchedPid = 0;
        try
        {
            object saveChanges = WdSaveOptions.wdDoNotSaveChanges;
            object originalFormat = Type.Missing;
            object routeDocument = Type.Missing;
            app.Quit(ref saveChanges, ref originalFormat, ref routeDocument);
        }
        finally
        {
            Marshal.ReleaseComObject(app);
        }

        // Word stays alive after Quit while any external client holds a ROT reference — wait
        // so the next call never attaches to the dying instance.
        OfficeAppHealth.WaitForExit(pid, logger);
        logger.LogInformation("Quit the launched Word instance after its last document was closed.");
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
                        var documents = app.Documents;
                        try
                        {
                            if (documents.Count == 0)
                            {
                                app.Quit();
                            }
                            else
                            {
                                logger.LogWarning(
                                    "Leaving the launched Word running: {Count} document(s) still open.",
                                    documents.Count);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(documents);
                        }
                    }
                }
                finally
                {
                    // One decrement per acquisition: the RCW is shared per COM identity.
                    Marshal.ReleaseComObject(app);
                }
            });
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "Failed to release the Word application cleanly.");
        }
    }
}
