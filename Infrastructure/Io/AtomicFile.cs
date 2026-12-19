using System.Collections.Concurrent;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Io;

internal static class AtomicFile
{
    private static readonly ConcurrentDictionary<string, object> PathGates = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Builds an export in a unique temporary file that keeps the target extension (so format
    /// sniffing by the producer works), then publishes it with a non-replacing move. A competing
    /// file at the target is reported as a conflict rather than overwritten.
    /// </summary>
    internal static void CreateExport(string path, Action<string> build, bool word = false)
    {
        var gate = PathGates.GetOrAdd(Path.GetFullPath(path), static _ => new object());
        lock (gate)
        {
            var full = Path.GetFullPath(path);
            var dir = Path.GetDirectoryName(full)!;
            var temp = Path.Combine(dir, $"{Path.GetFileNameWithoutExtension(full)}.{Guid.NewGuid():N}{Path.GetExtension(full)}");
            try
            {
                build(temp);
                var produced = new FileInfo(temp);
                if (!produced.Exists || produced.Length == 0)
                {
                    throw OfficeMcpException.FileIoError(path, new IOException("экспорт не создал непустой файл"));
                }

                try
                {
                    File.Move(temp, full);
                }
                catch (IOException) when (File.Exists(full))
                {
                    throw OfficeMcpException.FileAlreadyExists(path);
                }

            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                throw FileErrors.Classify(path, ex, word);
            }
            finally
            {
                TryDelete(temp);
            }
        }
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
        }
        catch (IOException)
        {
        }
        catch (UnauthorizedAccessException)
        {
        }
    }
}
