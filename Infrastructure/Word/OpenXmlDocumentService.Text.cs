using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>Text nodes: extraction, in-place replacement, paragraph/text building.</summary>
public sealed partial class OpenXmlDocumentService
{
    private static string ResolveStyle(Paragraph p, StyleDefinitionsPart? styles)
    {
        var id = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        if (id is null)
        {
            return "Normal";
        }

        var style = styles?.Styles?.Elements<Style>().FirstOrDefault(s => s.StyleId == id);
        var name = style?.StyleName?.Val?.Value;
        return name is null ? id : WordStyles.CanonicalFromXmlName(name) ?? name;
    }

    private static string ExtractText(Paragraph p)
    {
        CollectTextTokens(p, out var text);
        return text;
    }

    private readonly record struct TextToken(OpenXmlElement Element, int Start, int Length);

    /// <summary>
    /// Maps the paragraph's plain text (as ExtractText sees it) to the underlying nodes:
    /// Text elements plus TabChar ('\t') and Break/CarriageReturn ('\n'). Other nodes
    /// (drawings, field codes, bookmarks, comment anchors) contribute no characters.
    /// </summary>
    private static List<TextToken> CollectTextTokens(Paragraph p, out string text)
    {
        var tokens = new List<TextToken>();
        var sb = new StringBuilder();
        foreach (var el in OwnNodes(p))
        {
            switch (el)
            {
                case Text t when t.Text.Length > 0:
                    tokens.Add(new TextToken(el, sb.Length, t.Text.Length));
                    sb.Append(t.Text);
                    break;
                case TabChar:
                    tokens.Add(new TextToken(el, sb.Length, 1));
                    sb.Append('\t');
                    break;
                case Break or CarriageReturn:
                    tokens.Add(new TextToken(el, sb.Length, 1));
                    sb.Append('\n');
                    break;
            }
        }
        text = sb.ToString();
        return tokens;
    }

    /// <summary>
    /// Applies non-overlapping replacement spans (sorted by Start) to the paragraph's text
    /// nodes without rebuilding runs: text outside the spans keeps its node and formatting,
    /// the replacement is inserted into the node where each span starts.
    /// </summary>
    private static void ReplaceInParagraph(Paragraph p, IReadOnlyList<(int Start, int Length)> spans, string replacement)
    {
        if (spans.Count == 0)
        {
            return;
        }

        var tokens = CollectTextTokens(p, out _);
        foreach (var token in tokens)
        {
            var tokenEnd = token.Start + token.Length;
            var overlapping = spans.Where(s => s.Start < tokenEnd && s.Start + s.Length > token.Start).ToList();
            if (overlapping.Count == 0)
            {
                continue;
            }

            if (token.Element is Text t)
            {
                var sb = new StringBuilder();
                var pos = token.Start;
                foreach (var (start, length) in overlapping)
                {
                    var cut = Math.Max(start, token.Start);
                    sb.Append(t.Text, pos - token.Start, cut - pos);
                    if (start >= token.Start)
                    {
                        sb.Append(replacement);
                    }
                    pos = Math.Min(Math.Max(pos, start + length), tokenEnd);
                }
                sb.Append(t.Text, pos - token.Start, tokenEnd - pos);
                SetTextContent(t, sb.ToString());
            }
            else
            {
                // A tab/break covered by a span is removed; the replacement (if any) is
                // inserted before it when the span starts on this node.
                var parent = token.Element.Parent!;
                if (overlapping.Any(s => s.Start == token.Start))
                {
                    foreach (var node in BuildTextNodes(replacement))
                    {
                        parent.InsertBefore(node, token.Element);
                    }
                }
                token.Element.Remove();
            }
        }
    }

    /// <summary>Replaces the whole text of a paragraph, keeping its nodes' formatting.
    /// <paramref name="fullReplacement"/> is the cell-wide decision (own field/hyperlink OR any
    /// hidden text, R16-04); <paramref name="visibility"/> carries the cell's first visible and
    /// first hidden run properties.</summary>
    private static void SetParagraphText(Paragraph p, string newText, CellTextVisibility visibility, bool fullReplacement)
    {
        if (fullReplacement)
        {
            // R15-03: one rule for an own field OR an own hyperlink. A full overwrite must not
            // leave the new text inside a field result (Word would replace it with the field
            // value on update) nor inside a hyperlink label. Drop the paragraph's OWN fields and
            // replaceable text, but keep independent drawings, paired anchors and run formatting.
            // A field/hyperlink nested in a text box is not "own" and never reaches this branch.
            // R16-04: the donor is the cell's first VISIBLE run (even without properties); a
            // fully hidden cell keeps the first hidden run's properties with an explicit active
            // Vanish so intentionally hidden data is not revealed.
            var firstProps = visibility.HasVisible
                ? visibility.VisibleProperties
                : visibility.HasHidden
                    ? HiddenDonorProperties(visibility.HiddenProperties)
                    : FirstOwnRunProperties(p);
            foreach (var child in p.ChildElements.ToList())
            {
                switch (child)
                {
                    case ParagraphProperties:
                        break;
                    case SimpleField:
                        child.Remove();
                        break;
                    case Hyperlink link:
                        // R14-03: the link label is replaceable text. Keep the link only when it
                        // wraps an independent object or a paired anchor/comment marker.
                        StripReplaceableText(link, p);
                        if (!HasKeepableContent(link))
                        {
                            link.Remove();
                        }
                        break;
                    case Run run when HasIndependentObject(run) || HasCommentReference(run, p):
                        // Keep the drawing wrapper; strip only this run's replaceable text and
                        // own field markers. Never descend into the text box's nested content.
                        // A comment reference is not replaceable and survives the strip (R14-04).
                        StripReplaceableText(run, p);
                        break;
                    case Run:
                        child.Remove();
                        break;
                }
            }

            var plainRun = new Run();
            if (firstProps is not null)
            {
                plainRun.Append(firstProps);
            }
            AppendText(plainRun, newText);
            p.Append(plainRun);
            return;
        }

        var tokens = CollectTextTokens(p, out var text);
        if (tokens.Count == 0)
        {
            var run = new Run();
            AppendText(run, newText);
            p.Append(run);
            return;
        }
        ReplaceInParagraph(p, [(0, text.Length)], newText);
    }

    /// <summary>True when the paragraph carries a field in its OWN content, not a nested text box
    /// (nearest-Paragraph test mirrors CollectTextTokens, R11-02).</summary>
    private static bool HasOwnField(Paragraph p) =>
        p.Descendants<SimpleField>().Any(f => ReferenceEquals(f.Ancestors<Paragraph>().FirstOrDefault(), p))
        || p.Descendants<FieldChar>().Any(f => ReferenceEquals(f.Ancestors<Paragraph>().FirstOrDefault(), p));

    /// <summary>True when the paragraph carries a hyperlink in its OWN content (mirror of
    /// HasOwnField). A hyperlink nested in a text box is a separate region.</summary>
    private static bool HasOwnHyperlink(Paragraph p) =>
        p.Descendants<Hyperlink>().Any(h => ReferenceEquals(h.Ancestors<Paragraph>().FirstOrDefault(), p));

    /// <summary>R15-03: a full text replacement is required when the paragraph owns a field or a
    /// hyperlink — in-place replacement would insert the new text inside the wrapper. Shared by
    /// the write path (SetParagraphText) and the pre-write guard (EnsureSupportedCellContent).</summary>
    private static bool RequiresFullTextReplacement(Paragraph p) => HasOwnField(p) || HasOwnHyperlink(p);

    /// <summary>Clones the properties of the first run with non-empty OWN VISIBLE text (including
    /// text inside a hyperlink). Drawing-only, empty, hidden (Vanish), field-instruction and
    /// marker runs are skipped; nested text-box runs are a separate region. Returns null when no
    /// run qualifies or the chosen run has no properties (default formatting).</summary>
    private static RunProperties? FirstOwnRunProperties(Paragraph p)
    {
        foreach (var run in p.Descendants<Run>())
        {
            if (!ReferenceEquals(run.Ancestors<Paragraph>().FirstOrDefault(), p))
            {
                continue;
            }

            var props = run.RunProperties;
            if (props?.Vanish is { } vanish && (vanish.Val is null || vanish.Val.Value))
            {
                continue;
            }

            var hasVisibleText = run.ChildElements.Any(n =>
                (n is Text t && t.Text.Length > 0) || n is TabChar or Break or CarriageReturn);
            if (hasVisibleText)
            {
                return props?.CloneNode(true) as RunProperties;
            }
        }

        return null;
    }

    /// <summary>R16-04: visibility of the cell's own text fragments across all direct paragraphs
    /// in document order. A fragment is a run with non-empty own Text/TabChar/Break/CarriageReturn
    /// (field results and hyperlink labels count; instructions, markers, empty runs and nested
    /// text-box content do not). Active Vanish = element without Val or with Val=true; an explicit
    /// Val=false is visible. The first visible run is the formatting donor even when it has no
    /// properties (null — do not search for another run).</summary>
    private sealed record CellTextVisibility(
        bool HasVisible, bool HasHidden, RunProperties? VisibleProperties, RunProperties? HiddenProperties);

    private static CellTextVisibility AnalyzeCellTextVisibility(List<Paragraph> paragraphs)
    {
        var hasVisible = false;
        var hasHidden = false;
        RunProperties? visibleProps = null;
        RunProperties? hiddenProps = null;
        foreach (var p in paragraphs)
        {
            foreach (var run in p.Descendants<Run>())
            {
                if (!ReferenceEquals(run.Ancestors<Paragraph>().FirstOrDefault(), p))
                {
                    continue;
                }

                var hasText = run.ChildElements.Any(n =>
                    (n is Text t && t.Text.Length > 0) || n is TabChar or Break or CarriageReturn);
                if (!hasText)
                {
                    continue;
                }

                var props = run.RunProperties;
                if (props?.Vanish is { } vanish && (vanish.Val is null || vanish.Val.Value))
                {
                    if (!hasHidden)
                    {
                        hasHidden = true;
                        hiddenProps = props.CloneNode(true) as RunProperties;
                    }
                }
                else if (!hasVisible)
                {
                    hasVisible = true;
                    visibleProps = props?.CloneNode(true) as RunProperties;
                }

                if (hasVisible && hasHidden)
                {
                    return new CellTextVisibility(true, true, visibleProps, hiddenProps);
                }
            }
        }

        return new CellTextVisibility(hasVisible, hasHidden, visibleProps, hiddenProps);
    }

    /// <summary>R16-04: a fully hidden cell's donor — the first hidden run's properties with an
    /// explicit active Vanish (the clone already carries one; normalize its Val).</summary>
    private static RunProperties HiddenDonorProperties(RunProperties? hiddenProps)
    {
        var props = hiddenProps ?? new RunProperties();
        var vanish = props.GetFirstChild<Vanish>();
        if (vanish is null)
        {
            props.Append(new Vanish());
        }
        else
        {
            vanish.Val = true;
        }

        return props;
    }

    /// <summary>Removes the wrapper's OWN replaceable text and field markers (R14-02): nodes whose
    /// nearest paragraph is <paramref name="owner"/>. Nested text-box paragraphs keep their content.
    /// Call before detaching the wrapper from its paragraph.</summary>
    private static void StripReplaceableText(OpenXmlElement wrapper, Paragraph owner)
    {
        foreach (var node in wrapper.Descendants<OpenXmlElement>().ToList())
        {
            if (IsReplaceableText(node) && ReferenceEquals(NearestParagraphBoundary(node), owner))
            {
                node.Remove();
            }
        }
    }

    /// <summary>Nearest paragraph boundary, counting an unknown w:p (Word-form SDT content) as a
    /// boundary too, so nested text-box text is never treated as the owner's own.</summary>
    private static OpenXmlElement? NearestParagraphBoundary(OpenXmlElement node) =>
        node.Ancestors().FirstOrDefault(a => a is Paragraph || (a is OpenXmlUnknownElement u && u.LocalName == "p"));

    /// <summary>R18-08: the paragraph's own nodes in document order — nested text-box/SDT
    /// paragraphs are separate regions. Shared coordinate surface for reading, formatting
    /// and comments.</summary>
    private static IEnumerable<OpenXmlElement> OwnNodes(Paragraph p) =>
        p.Descendants<OpenXmlElement>().Where(node => ReferenceEquals(NearestParagraphBoundary(node), p));

    /// <summary>Characters a node contributes to the plain-text surface (text, tab, break).</summary>
    private static int TokenLength(OpenXmlElement node) => node switch
    {
        Text t => t.Text.Length,
        TabChar or Break or CarriageReturn => 1,
        _ => 0,
    };

    /// <summary>Replaceable text/field nodes, typed or unknown (the SDK parses Word-form run-level
    /// SDT content as OpenXmlUnknownElement).</summary>
    private static bool IsReplaceableText(OpenXmlElement node) =>
        node is Text or TabChar or Break or CarriageReturn or FieldChar or FieldCode or FieldData or SimpleField
        || (node is OpenXmlUnknownElement u && u.LocalName is "t" or "tab" or "br" or "cr" or "fldChar" or "instrText" or "fldData" or "fldSimple");

    private static bool IsAnchorMarker(OpenXmlElement node) =>
        node is BookmarkStart or BookmarkEnd or CommentRangeStart or CommentRangeEnd or CommentReference
        || (node is OpenXmlUnknownElement u && u.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "commentReference");

    /// <summary>True when a stripped hyperlink still carries something worth keeping.</summary>
    private static bool HasKeepableContent(OpenXmlElement el) =>
        HasIndependentObject(el) || el.Descendants<OpenXmlElement>().Any(IsAnchorMarker);

    /// <summary>True when the wrapper carries a comment reference in the owner's own content
    /// (R14-04). Call before detaching the wrapper; nested text-box references are excluded.</summary>
    private static bool HasCommentReference(OpenXmlElement el, Paragraph owner) =>
        el.Descendants<OpenXmlElement>().Any(n =>
            (n is CommentReference || (n is OpenXmlUnknownElement u && u.LocalName == "commentReference"))
            && ReferenceEquals(NearestParagraphBoundary(n), owner));

    private static bool HasOwnReplaceableContent(OpenXmlElement wrapper, Paragraph owner) =>
        wrapper.Descendants<OpenXmlElement>().Any(n =>
            (IsReplaceableText(n) || IsAnchorMarker(n)) && ReferenceEquals(NearestParagraphBoundary(n), owner));

    private static bool HasOwnUnknownReplaceableContent(OpenXmlElement wrapper, Paragraph owner) =>
        wrapper.Descendants<OpenXmlUnknownElement>().Any(n =>
            (IsReplaceableText(n) || IsAnchorMarker(n)) && ReferenceEquals(NearestParagraphBoundary(n), owner));

    /// <summary>True when the element wraps an independent drawing that must survive a text overwrite.</summary>
    private static bool HasIndependentObject(OpenXmlElement el) =>
        el.Descendants<Picture>().Any() || el.Descendants<Drawing>().Any() || el.Descendants<AlternateContent>().Any()
        || el.Descendants<OpenXmlUnknownElement>().Any(u => u.LocalName is "pict" or "drawing" or "AlternateContent");

    private static void SetTextContent(Text t, string value)
    {
        if (!value.Contains('\n') && !value.Contains('\t'))
        {
            t.Text = value;
            t.Space = SpaceProcessingModeValues.Preserve;
            return;
        }

        var parent = t.Parent!;
        foreach (var node in BuildTextNodes(value))
        {
            parent.InsertBefore(node, t);
        }
        t.Remove();
    }

    private static Paragraph BuildParagraph(string text, string styleId, bool pageBreakBefore)
    {
        var p = new Paragraph();
        var props = new ParagraphProperties();
        props.Append(new ParagraphStyleId { Val = styleId });
        if (pageBreakBefore)
        {
            props.Append(new PageBreakBefore());
        }
        p.Append(props);

        var run = new Run();
        AppendText(run, text);
        p.Append(run);
        return p;
    }

    private static void AppendText(Run run, string text)
    {
        foreach (var node in BuildTextNodes(text))
        {
            run.Append(node);
        }
    }

    private static IEnumerable<OpenXmlElement> BuildTextNodes(string text)
    {
        // CRLF/CR are line breaks just like LF (matches word_live_* '\v' handling);
        // a raw CR in <w:t> would render as whitespace, not a break.
        text = text.Replace("\r\n", "\n").Replace("\r", "\n");
        var sb = new StringBuilder();
        foreach (var ch in text)
        {
            if (ch == '\n' || ch == '\t')
            {
                if (sb.Length > 0)
                {
                    yield return new Text(sb.ToString()) { Space = SpaceProcessingModeValues.Preserve };
                    sb.Clear();
                }
                yield return ch == '\n' ? new Break() : new TabChar();
            }
            else
            {
                sb.Append(ch);
            }
        }
        if (sb.Length > 0)
        {
            yield return new Text(sb.ToString()) { Space = SpaceProcessingModeValues.Preserve };
        }
    }

    private static void EnsureNormalStyle(MainDocumentPart main)
    {
        var part = main.StyleDefinitionsPart ?? main.AddNewPart<StyleDefinitionsPart>();
        part.Styles ??= new Styles();
        if (!part.Styles.Elements<Style>().Any(s => s.StyleId == "Normal"))
        {
            var normal = new Style { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true };
            normal.Append(new StyleName { Val = "normal" });
            part.Styles.Append(normal);
        }
    }
}
