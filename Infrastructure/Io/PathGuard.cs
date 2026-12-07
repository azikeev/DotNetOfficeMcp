using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Io;

/// <summary>
/// Validates tool file-path arguments: normalizes them and optionally restricts access
/// to a whitelist of root directories (OFFICEMCP_ALLOWED_DIRS, ';'-separated).
/// An empty whitelist means "no restriction".
/// </summary>
public sealed class PathGuard
{
    public const string AllowedDirsEnvVar = "OFFICEMCP_ALLOWED_DIRS";

    private readonly string[] _allowedRoots;

    public PathGuard(IEnumerable<string>? allowedRoots = null)
    {
        _allowedRoots = (allowedRoots ?? [])
            .Where(r => !string.IsNullOrWhiteSpace(r))
            .Select(NormalizeRoot)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public static PathGuard FromEnvironment() =>
        new(Environment.GetEnvironmentVariable(AllowedDirsEnvVar)?
            .Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));

    public bool IsWhitelistEnabled => _allowedRoots.Length > 0;

    public IReadOnlyList<string> AllowedRoots => _allowedRoots;

    /// <summary>Returns the normalized absolute path or throws <see cref="OfficeMcpException"/>.</summary>
    public string ValidateFilePath(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            throw OfficeMcpException.InvalidPath(path ?? "", "путь пуст");
        }

        if (path.IndexOfAny(Path.GetInvalidPathChars()) >= 0)
        {
            throw OfficeMcpException.InvalidPath(path, "недопустимые символы");
        }

        string full;
        try
        {
            full = Path.GetFullPath(path);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            throw OfficeMcpException.InvalidPath(path, ex.Message);
        }

        if (IsWhitelistEnabled && !IsUnderAllowedRoot(full))
        {
            throw OfficeMcpException.PathNotAllowed(full);
        }

        return full;
    }

    public string ValidateExistingFile(string path)
    {
        var full = ValidateFilePath(path);
        if (!File.Exists(full))
        {
            throw OfficeMcpException.FileNotFound(full);
        }

        return full;
    }

    private bool IsUnderAllowedRoot(string fullPath) =>
        _allowedRoots.Any(root =>
            fullPath.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) ||
            fullPath.Equals(root, StringComparison.OrdinalIgnoreCase));

    private static string NormalizeRoot(string root)
    {
        var full = Path.GetFullPath(root);
        return full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
    }
}
