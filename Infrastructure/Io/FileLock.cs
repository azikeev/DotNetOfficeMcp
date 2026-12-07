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
            return true;
        }
    }

    public static void EnsureNotLocked(string path)
    {
        if (IsLocked(path))
        {
            throw OfficeMcpException.FileLockedByExcel(path);
        }
    }
}
