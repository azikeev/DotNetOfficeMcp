using System.Collections.Concurrent;
using System.Security.Cryptography;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Io;

/// <summary>
/// Edits a file through a temporary copy in the same directory and atomically replaces the
/// original only after the edit succeeds, so a failed operation never corrupts the source.
/// Edits of the same path are serialized in-process; every successful write bumps a per-path
/// generation, so a nested edit is rejected as a conflict even if it restored the original
/// metadata (Monitor is reentrant, so it does not deadlock). The metadata snapshot additionally
/// guards against external processes, though a cross-process change between the check and
/// File.Replace cannot be fully excluded without locking the file itself.
/// </summary>
internal static class AtomicFile
{
    private sealed class PathGate
    {
        public long Generation;
    }

    private static readonly ConcurrentDictionary<string, PathGate> PathGates = new(StringComparer.OrdinalIgnoreCase);

    public static void Edit(string path, Action<string> edit, bool word = false) =>
        Edit<object?>(path, temp =>
        {
            edit(temp);
            return null;
        }, word);

    public static T Edit<T>(string path, Func<string, T> edit, bool word = false) =>
        EditCore(path, edit, word, static (src, dst) => File.Copy(src, dst, overwrite: false));

    internal static T EditCore<T>(string path, Func<string, T> edit, bool word, Action<string, string> copy)
    {
        var gate = PathGates.GetOrAdd(Path.GetFullPath(path), static _ => new PathGate());
        lock (gate)
        {
            var generation = gate.Generation;
            var temp = $"{path}.{Guid.NewGuid():N}.tmp";
            try
            {
                // Snapshot before copying so an external write during the copy is still detected.
                var original = new FileInfo(path);
                var stamp = (original.Length, original.LastWriteTimeUtc);
                copy(path, temp);
                original.Refresh();
                if (!original.Exists || (original.Length, original.LastWriteTimeUtc) != stamp)
                {
                    throw OfficeMcpException.FileConflict(path);
                }

                var copyHash = HashFile(temp);
                var result = edit(temp);
                original.Refresh();
                if (!original.Exists || (original.Length, original.LastWriteTimeUtc) != stamp || gate.Generation != generation)
                {
                    throw OfficeMcpException.FileConflict(path);
                }

                // Metadata can be restored by an external writer; compare actual bytes before replacing.
                if (!HashFile(path).SequenceEqual(copyHash))
                {
                    throw OfficeMcpException.FileConflict(path);
                }

                File.Replace(temp, path, destinationBackupFileName: null);
                gate.Generation++;
                return result;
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

    /// <summary>
    /// Builds a new file in a temporary location and moves it to the target only after the
    /// build succeeds, so a failed create never leaves a half-built target behind.
    /// </summary>
    public static void Create(string path, Action<string> build, bool word = false)
    {
        var gate = PathGates.GetOrAdd(Path.GetFullPath(path), static _ => new PathGate());
        lock (gate)
        {
            var temp = $"{path}.{Guid.NewGuid():N}.tmp";
            try
            {
                build(temp);
                File.Move(temp, path);
                gate.Generation++;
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

    /// <summary>
    /// Builds an export in a unique temporary file that keeps the target extension (so format
    /// sniffing by the producer works), then publishes it with a non-replacing move. A competing
    /// file at the target is reported as a conflict rather than overwritten.
    /// </summary>
    internal static void CreateExport(string path, Action<string> build, bool word = false)
    {
        var gate = PathGates.GetOrAdd(Path.GetFullPath(path), static _ => new PathGate());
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

                gate.Generation++;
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

    private static byte[] HashFile(string path)
    {
        using var stream = File.OpenRead(path);
        return SHA256.HashData(stream);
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
