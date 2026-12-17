using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Io;

/// <summary>
/// Detects write locks on workbook files. Excel keeps open workbooks locked for writing,
/// so Open XML cannot save them - the agent must be redirected to excel_live_* tools.
/// </summary>
public static class FileLock
{
    public static bool IsLocked(string path)
    {
        try
        {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            return false;
        }
        catch (IOException)
        {
            return true;
        }
        catch (UnauthorizedAccessException)
        {
            // Access denial (ACL/read-only) is not a write lock.
            return false;
        }
    }

    public static void EnsureNotLocked(string path) => EnsureNotLocked(path, word: false);

    public static void EnsureNotLocked(string path, bool word)
    {
        try
        {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw FileErrors.Classify(path, ex, word);
        }
    }
}
