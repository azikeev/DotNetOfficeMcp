namespace OfficeDotNetMCP.Infrastructure.Word;

internal static class WordFormatting
{
    internal static string[] AppliedNames(WordFormatSpec spec)
    {
        var names = new List<string>();
        if (spec.Bold is not null) { names.Add("bold"); }
        if (spec.Italic is not null) { names.Add("italic"); }
        if (spec.Underline is not null) { names.Add("underline"); }
        if (spec.Size is not null) { names.Add("size"); }
        if (spec.Color is not null) { names.Add("color"); }
        if (spec.Font is not null) { names.Add("font"); }
        if (spec.Alignment is not null) { names.Add("alignment"); }
        if (spec.Style is not null) { names.Add("style"); }
        if (spec.SpaceBefore is not null) { names.Add("spaceBefore"); }
        if (spec.SpaceAfter is not null) { names.Add("spaceAfter"); }
        if (spec.LineSpacing is not null) { names.Add("lineSpacing"); }
        if (spec.List is not null) { names.Add("list"); }
        if (spec.KeepWithNext is not null) { names.Add("keepWithNext"); }
        if (spec.KeepTogether is not null) { names.Add("keepTogether"); }
        return [.. names];
    }
}
