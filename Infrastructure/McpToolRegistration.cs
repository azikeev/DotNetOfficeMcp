using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using ModelContextProtocol.Server;

namespace OfficeDotNetMCP.Infrastructure;

/// <summary>
/// Allow/deny filter for tool names. Patterns are comma-separated, case-insensitive,
/// '*' matches any substring. An empty allow list means "everything"; deny wins over allow.
/// </summary>
public sealed class McpToolFilter
{
    private readonly (Regex Regex, string Pattern)[] _allow;
    private readonly (Regex Regex, string Pattern)[] _deny;
    private readonly HashSet<string> _usedPatterns = new(StringComparer.OrdinalIgnoreCase);

    public McpToolFilter(string? allow, string? deny)
    {
        _allow = Parse(allow);
        _deny = Parse(deny);
    }

    public bool Allows(string name)
    {
        var allowed = _allow.Length == 0;
        foreach (var (regex, pattern) in _allow)
        {
            if (regex.IsMatch(name))
            {
                allowed = true;
                _usedPatterns.Add(pattern);
            }
        }
        foreach (var (regex, pattern) in _deny)
        {
            if (regex.IsMatch(name))
            {
                _usedPatterns.Add(pattern);
                return false;
            }
        }
        return allowed;
    }

    /// <summary>Patterns that matched no tool — likely typos; surfaced as a startup warning.</summary>
    public IEnumerable<string> UnusedPatterns =>
        _allow.Concat(_deny)
            .Select(t => t.Pattern)
            .Where(p => !_usedPatterns.Contains(p))
            .Distinct(StringComparer.OrdinalIgnoreCase);

    private static (Regex, string)[] Parse(string? value) =>
        (value ?? string.Empty)
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(p => (
                new Regex("^" + Regex.Escape(p).Replace("\\*", ".*") + "$",
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant),
                p))
            .ToArray();
}

public static class McpToolRegistrationExtensions
{
    /// <summary>
    /// Registers the [McpServerTool] methods of <paramref name="toolType"/> that pass the filter,
    /// one McpServerTool per method. Returns the number of registered tools.
    /// </summary>
    public static int WithFilteredTools(this IMcpServerBuilder builder, Type toolType, McpToolFilter filter)
    {
        var isStatic = toolType.IsAbstract && toolType.IsSealed;
        if (!isStatic)
        {
            builder.Services.TryAddSingleton(toolType);
        }

        var count = 0;
        foreach (var method in toolType.GetMethods(
                     BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly))
        {
            var attribute = method.GetCustomAttribute<McpServerToolAttribute>();
            if (attribute is null)
            {
                continue;
            }

            var name = attribute.Name ?? method.Name;
            if (!filter.Allows(name))
            {
                continue;
            }

            var tool = method.IsStatic
                ? McpServerTool.Create(method, (object?)null, null)
                : McpServerTool.Create(method, request => request.Services!.GetRequiredService(toolType), null);
            builder.WithTools([tool]);
            count++;
        }
        return count;
    }
}
