using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging;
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
            return _app;
        }

        if (RunningObjectTable.TryGetObject(IsWordAppMoniker, out var obj))
        {
            try
            {
                _app = (WordApplication)obj;
                _launchedByUs = false;
                logger.LogInformation("Attached to a running Word instance (application moniker).");
                return _app;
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
                    _app = document.Application;
                    _launchedByUs = false;
                    logger.LogInformation("Attached to a running Word instance (document moniker).");
                    return _app;
                }
                finally
                {
                    ComRelease.Release(document);
                }
            }

            ComRelease.Release(docObj);
        }

        return null;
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
        app.Visible = true; // Live mode: changes must be visible to the user.
        logger.LogInformation("Launched a new Word instance.");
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
