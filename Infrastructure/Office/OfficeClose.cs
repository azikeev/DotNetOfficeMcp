using System.Runtime.ExceptionServices;

namespace OfficeDotNetMCP.Infrastructure.Office;

/// <summary>
/// Runs a document/workbook close and its cleanup so that cleanup always executes, the close
/// error (if any) is preserved for the caller, and a cleanup error is only logged.
/// </summary>
internal static class OfficeClose
{
    internal static void CloseAndCleanup(Action close, Action cleanup, Action<Exception> warn)
    {
        Exception? closeError = null;
        try
        {
            close();
        }
        catch (Exception ex)
        {
            closeError = ex;
        }

        try
        {
            cleanup();
        }
        catch (Exception ex)
        {
            warn(ex);
        }

        if (closeError is not null)
        {
            ExceptionDispatchInfo.Capture(closeError).Throw();
        }
    }
}
