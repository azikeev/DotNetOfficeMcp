using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Io;

public static class FileLock
{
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
