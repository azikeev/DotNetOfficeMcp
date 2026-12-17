using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Io;

/// <summary>
/// Maps file-system exceptions to agent-facing errors: a sharing/lock violation means the
/// file is open in Excel/Word, an ACL or read-only problem is access denial, anything else
/// (disk full, network drop) is a generic I/O error.
/// </summary>
internal static class FileErrors
{
    public static OfficeMcpException Classify(string path, Exception ex, bool word = false)
    {
        if (ex is UnauthorizedAccessException)
        {
            return OfficeMcpException.FileAccessDenied(path);
        }

        if (ex is IOException io)
        {
            var win32Error = io.HResult & 0xFFFF;
            if (win32Error is 32 or 33) // ERROR_SHARING_VIOLATION / ERROR_LOCK_VIOLATION
            {
                return word ? OfficeMcpException.FileLockedByWord(path) : OfficeMcpException.FileLockedByExcel(path);
            }
        }

        return OfficeMcpException.FileIoError(path, ex);
    }
}
