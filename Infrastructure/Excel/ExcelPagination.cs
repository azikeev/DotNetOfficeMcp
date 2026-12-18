using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

public sealed record ExcelPage<T>(T[] Items, bool Truncated, long? NextIndex);

internal sealed class PageBuilder<T>
{
    private readonly long start;
    private readonly int limit;
    private readonly List<T> items = [];
    private long skipped;

    public PageBuilder(long startIndex, int maxResults)
    {
        if (startIndex < 0 || maxResults is < 1 or > 2000)
            throw OfficeMcpException.InvalidData("Укажите startIndex ≥ 0 и maxResults от 1 до 2000.");
        start = startIndex;
        limit = maxResults;
    }

    // Only materialize the requested items. The next match proves there is a continuation.
    public bool Add(Func<T> read)
    {
        if (skipped < start) { skipped++; return true; }
        if (items.Count == limit) return false;
        items.Add(read());
        return true;
    }

    public ExcelPage<T> Finish(bool more = false) =>
        new([.. items], more, more ? checked(start + items.Count) : null);
}
