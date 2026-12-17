namespace OfficeDotNetMCP.Infrastructure.Com;

/// <summary>
/// Acquires a 1-based COM collection into a list, releasing every already-acquired element
/// exactly once if a later acquisition throws, so a partial failure never leaks RCWs.
/// </summary>
internal static class ComCollection
{
    internal static List<T> Acquire<T>(int count, Func<int, T> get, Action<T> release)
        where T : class
    {
        var result = new List<T>();
        try
        {
            for (var i = 1; i <= count; i++)
            {
                result.Add(get(i));
            }
        }
        catch
        {
            foreach (var item in result)
            {
                release(item);
            }

            throw;
        }

        return result;
    }
}
