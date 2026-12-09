using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using Cp = DocumentFormat.OpenXml.CustomProperties;
using Vt = DocumentFormat.OpenXml.VariantTypes;
using DW = DocumentFormat.OpenXml.Drawing;
using DWG = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>
/// File-mode Word operations on .docx via Open XML - no installed Word required.
/// Paragraphs are addressed by 1-based index among top-level body paragraphs (table cell
/// paragraphs are not counted, matching word_live_*). Styles use canonical locale-independent
/// names. Text replacement rebuilds runs of affected paragraphs: per-run formatting is
/// normalized to the first run's formatting and hyperlinks inside them are dropped.
/// </summary>
public sealed class OpenXmlDocumentService(PathGuard paths)
{
    public string CreateDocument(string path, IReadOnlyList<ParagraphSeed>? paragraphs = null)
    {
        var full = paths.ValidateFilePath(path);
        if (File.Exists(full))
        {
            throw OfficeMcpException.WordFileAlreadyExists(full);
        }

        Directory.CreateDirectory(Path.GetDirectoryName(full)!);

        using var doc = WordprocessingDocument.Create(full, WordprocessingDocumentType.Document);
        var main = doc.AddMainDocumentPart();
        main.Document = new Document(new Body());
        EnsureNormalStyle(main);

        var body = main.Document!.Body!;
        var seeds = paragraphs is null or { Count: 0 } ? [new ParagraphSeed("")] : paragraphs;
        foreach (var seed in seeds)
        {
            var entry = WordStyles.Resolve(seed.Style);
            var styleId = EnsureStyle(main, entry);
            body.Append(BuildParagraph(seed.Text ?? "", styleId, pageBreakBefore: false));
        }

        body.Append(new SectionProperties());
        main.Document.Save();
        return full;
    }

    public ReadTextResult ReadText(string path, int startIndex = 1, int maxParagraphs = 200)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var main = GetMainPart(doc);
        var paras = main.Document!.Body!.Elements<Paragraph>().ToList();
        WordValidation.ValidatePage(startIndex, maxParagraphs, paras.Count);

        var styles = main.StyleDefinitionsPart;
        var slice = paras.Skip(startIndex - 1).Take(maxParagraphs)
            .Select((p, k) => new ParagraphInfo(startIndex + k, ResolveStyle(p, styles), ExtractText(p)))
            .ToArray();
        int? next = startIndex + slice.Length <= paras.Count ? startIndex + slice.Length : null;
        return new ReadTextResult(paras.Count, startIndex, slice, next);
    }

    public DocumentStructure GetStructure(string path)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;
        var styles = main.StyleDefinitionsPart;

        var headings = new List<HeadingInfo>();
        var index = 0;
        foreach (var p in body.Elements<Paragraph>())
        {
            index++;
            var style = ResolveStyle(p, styles);
            var level = WordStyles.HeadingLevel(style);
            if (level > 0)
            {
                headings.Add(new HeadingInfo(index, level, ExtractText(p)));
            }
        }

        var sectionCount = body.Elements<SectionProperties>().Count()
            + body.Descendants<ParagraphProperties>().Count(pp => pp.SectionProperties is not null);

        return new DocumentStructure(
            index,
            [.. headings],
            body.Elements<Table>().Count(),
            body.Descendants<Drawing>().Count(),
            sectionCount);
    }

    public InsertResult InsertParagraphs(string path, string[] texts, string? style = null,
        string? position = null, int? index = null, bool pageBreakBefore = false)
    {
        var pos = WordValidation.NormalizePosition(position);
        var entry = WordStyles.Resolve(style);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;
        var paras = body.Elements<Paragraph>().ToList();
        WordValidation.ValidateInsert(texts, pos, index, paras.Count);

        var styleId = EnsureStyle(main, entry);
        var firstIndex = pos == "before" ? index!.Value : pos == "after" ? index!.Value + 1 : paras.Count + 1;
        var newParas = texts.Select((t, k) => BuildParagraph(t ?? "", styleId, pageBreakBefore && k == 0)).ToList();

        if (pos == "before")
        {
            var anchor = paras[index!.Value - 1];
            foreach (var p in newParas)
            {
                body.InsertBefore(p, anchor);
            }
        }
        else if (pos == "after")
        {
            OpenXmlElement current = paras[index!.Value - 1];
            foreach (var p in newParas)
            {
                current = current.InsertAfterSelf(p);
            }
        }
        else
        {
            var sectPr = body.Elements<SectionProperties>().FirstOrDefault();
            foreach (var p in newParas)
            {
                if (sectPr is not null)
                {
                    body.InsertBefore(p, sectPr);
                }
                else
                {
                    body.Append(p);
                }
            }
        }

        main.Document.Save();
        return new InsertResult(texts.Length, firstIndex, body.Elements<Paragraph>().Count());
    }

    public DeleteResult DeleteParagraphs(string path, int startIndex, int? endIndex = null)
    {
        var end = endIndex ?? startIndex;
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;
        var paras = body.Elements<Paragraph>().ToList();
        WordValidation.ValidateDelete(startIndex, end, paras.Count);

        for (var i = startIndex - 1; i < end; i++)
        {
            paras[i].Remove();
        }

        // A Word body must keep at least one paragraph (Word itself keeps an empty one).
        if (!body.Elements<Paragraph>().Any())
        {
            var empty = new Paragraph();
            var sectPr = body.Elements<SectionProperties>().FirstOrDefault();
            if (sectPr is not null)
            {
                body.InsertBefore(empty, sectPr);
            }
            else
            {
                body.Append(empty);
            }
        }

        main.Document.Save();
        return new DeleteResult(end - startIndex + 1, body.Elements<Paragraph>().Count());
    }

    public ReplaceResult ReplaceText(string path, string find, string replace,
        bool matchCase = false, bool wholeWord = false, int maxReplacements = 1000)
    {
        WordValidation.ValidateReplace(find, replace, maxReplacements);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        var regex = BuildFindRegex(find, matchCase, wholeWord);
        var literalReplacement = replace.Replace("$", "$$");

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;

        var matches = new List<ReplaceMatch>();
        var index = 0;
        foreach (var p in body.Elements<Paragraph>().ToList())
        {
            index++;
            if (matches.Count >= maxReplacements)
            {
                break;
            }

            var text = ExtractText(p);
            var found = regex.Matches(text);
            var allowed = Math.Min(found.Count, maxReplacements - matches.Count);
            if (allowed == 0)
            {
                continue;
            }

            for (var k = 0; k < allowed; k++)
            {
                matches.Add(new ReplaceMatch(index, found[k].Index));
            }

            var newText = regex.Replace(text, literalReplacement, allowed);
            RebuildParagraphText(p, newText);
        }

        main.Document.Save();
        return new ReplaceResult(matches.Count, [.. matches]);
    }

    internal static Regex BuildFindRegex(string find, bool matchCase, bool wholeWord)
    {
        var pattern = Regex.Escape(find);
        if (wholeWord)
        {
            pattern = $@"(?<!\w){pattern}(?!\w)";
        }
        return new Regex(pattern, matchCase ? RegexOptions.None : RegexOptions.IgnoreCase);
    }

    private string ValidateExisting(string path)
    {
        var full = paths.ValidateFilePath(path);
        if (!File.Exists(full))
        {
            throw OfficeMcpException.WordFileNotFound(full);
        }
        return full;
    }

    private static void EnsureNotWordLocked(string path)
    {
        if (FileLock.IsLocked(path))
        {
            throw OfficeMcpException.FileLockedByWord(path);
        }
    }

    private static MainDocumentPart GetMainPart(WordprocessingDocument doc) =>
        doc.MainDocumentPart ?? throw OfficeMcpException.InvalidData("файл не является документом Word (.docx).");

    private static WordprocessingDocument OpenRead(string path)
    {
        try
        {
            return WordprocessingDocument.Open(path, isEditable: false);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw OfficeMcpException.FileLockedByWord(path);
        }
    }

    private static WordprocessingDocument OpenWrite(string path)
    {
        try
        {
            return WordprocessingDocument.Open(path, isEditable: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw OfficeMcpException.FileLockedByWord(path);
        }
    }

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
        var sb = new StringBuilder();
        foreach (var el in p.Descendants<OpenXmlElement>())
        {
            switch (el)
            {
                case Text t:
                    sb.Append(t.Text);
                    break;
                case TabChar:
                    sb.Append('\t');
                    break;
                case Break or CarriageReturn:
                    sb.Append('\n');
                    break;
            }
        }
        return sb.ToString();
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

    private static void RebuildParagraphText(Paragraph p, string newText)
    {
        var props = p.ParagraphProperties;
        var runProps = p.Descendants<Run>().FirstOrDefault()?.RunProperties?.CloneNode(true);
        p.RemoveAllChildren();
        if (props is not null)
        {
            p.Append(props);
        }

        var run = new Run();
        if (runProps is not null)
        {
            run.Append(runProps);
        }
        AppendText(run, newText);
        p.Append(run);
    }

    private static void AppendText(Run run, string text)
    {
        var sb = new StringBuilder();
        void Flush()
        {
            if (sb.Length > 0)
            {
                run.Append(new Text(sb.ToString()) { Space = SpaceProcessingModeValues.Preserve });
                sb.Clear();
            }
        }

        foreach (var ch in text)
        {
            if (ch == '\n')
            {
                Flush();
                run.Append(new Break());
            }
            else if (ch == '\t')
            {
                Flush();
                run.Append(new TabChar());
            }
            else
            {
                sb.Append(ch);
            }
        }
        Flush();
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

    // -----------------------------------------------------------------------
    // Stage 4.2: formatting, headers/footers, page setup
    // -----------------------------------------------------------------------

    public FormatResult SetFormat(string path, int paragraphIndex, int? charStart, int? charEnd, WordFormatSpec spec)
    {
        WordValidation.ValidateFormatSpec(spec, charStart, charEnd);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var paras = main.Document!.Body!.Elements<Paragraph>().ToList();
        if (paragraphIndex < 1 || paragraphIndex > paras.Count)
        {
            throw OfficeMcpException.InvalidData($"paragraphIndex {paragraphIndex} вне диапазона: в документе {paras.Count} абзацев.");
        }

        var p = paras[paragraphIndex - 1];
        var textLength = ExtractText(p).Length;
        var start = charStart ?? 0;
        var end = charEnd ?? textLength;
        if (WordValidation.HasCharAttributes(spec))
        {
            WordValidation.ValidateCharRange(start, end, textLength);
            ApplyCharFormat(p, start, end, spec);
        }
        ApplyParagraphFormat(p, main, spec);

        main.Document.Save();
        return new FormatResult(paragraphIndex, start, end, AppliedNames(spec));
    }

    public HeaderFooterResult SetHeaderFooter(string path, string part, string text = "",
        bool pageNumber = false, string? alignment = null)
    {
        var kind = WordValidation.NormalizeHeaderFooterPart(part);
        var align = WordValidation.NormalizeAlignment(alignment);
        text ??= "";
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var sectPr = EnsureBodySectionProperties(main.Document!.Body!);

        if (kind == "header")
        {
            var reference = sectPr.Elements<HeaderReference>().FirstOrDefault(r => r.Type?.Value == HeaderFooterValues.Default);
            HeaderPart? headerPart = reference?.Id?.Value is { } id ? main.GetPartById(id) as HeaderPart : null;
            if (headerPart is null)
            {
                headerPart = main.AddNewPart<HeaderPart>();
                sectPr.Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(headerPart) });
            }
            headerPart.Header = new Header(BuildHeaderFooterParagraph(text, pageNumber, align));
            headerPart.Header.Save();
        }
        else
        {
            var reference = sectPr.Elements<FooterReference>().FirstOrDefault(r => r.Type?.Value == HeaderFooterValues.Default);
            FooterPart? footerPart = reference?.Id?.Value is { } id ? main.GetPartById(id) as FooterPart : null;
            if (footerPart is null)
            {
                footerPart = main.AddNewPart<FooterPart>();
                sectPr.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) });
            }
            footerPart.Footer = new Footer(BuildHeaderFooterParagraph(text, pageNumber, align));
            footerPart.Footer.Save();
        }

        main.Document.Save();
        return new HeaderFooterResult(kind, text, pageNumber, align);
    }

    public PageSetupResult SetPageSetup(string path, WordPageSetupSpec spec)
    {
        WordValidation.ValidatePageSetup(spec);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var sectPr = EnsureBodySectionProperties(main.Document!.Body!);

        var pageSize = sectPr.GetFirstChild<PageSize>();
        if (pageSize is null)
        {
            pageSize = new PageSize { Width = 11906, Height = 16838 };
            InsertSectPrChild(sectPr, pageSize, afterPageSize: false);
        }
        if (WordPageSizes.Resolve(spec.PaperSize) is { } paper)
        {
            pageSize.Width = paper.WidthTwips;
            pageSize.Height = paper.HeightTwips;
        }
        if (WordPageSizes.NormalizeOrientation(spec.Orientation) is { } orient)
        {
            pageSize.Orient = orient == "landscape" ? PageOrientationValues.Landscape : PageOrientationValues.Portrait;
        }
        var landscape = pageSize.Orient?.Value == PageOrientationValues.Landscape;
        uint w = pageSize.Width!, h = pageSize.Height!;
        if (landscape != w > h)
        {
            (pageSize.Width, pageSize.Height) = (h, w);
        }

        var margin = sectPr.GetFirstChild<PageMargin>();
        if (margin is null)
        {
            margin = new PageMargin { Top = 1134, Bottom = 1134, Left = 1701, Right = 850, Header = 708, Footer = 708, Gutter = 0 };
            InsertSectPrChild(sectPr, margin, afterPageSize: true);
        }
        if (spec.MarginTop is { } mt) { margin.Top = (int)Math.Round(mt * 20); }
        if (spec.MarginBottom is { } mb) { margin.Bottom = (int)Math.Round(mb * 20); }
        if (spec.MarginLeft is { } ml) { margin.Left = (uint)Math.Round(ml * 20); }
        if (spec.MarginRight is { } mr) { margin.Right = (uint)Math.Round(mr * 20); }

        main.Document.Save();
        return ReadPageSetup(pageSize, margin);
    }

    internal static PageSetupResult ReadPageSetup(PageSize pageSize, PageMargin margin) => new(
        pageSize.Orient?.Value == PageOrientationValues.Landscape ? "landscape" : "portrait",
        WordPageSizes.NameFromDimensions(pageSize.Width!, pageSize.Height!),
        (margin.Top ?? 0) / 20.0, (margin.Bottom ?? 0) / 20.0, (margin.Left ?? 0) / 20.0, (margin.Right ?? 0) / 20.0);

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
        return [.. names];
    }

    internal static JustificationValues MapAlignment(string alignment) => alignment switch
    {
        "center" => JustificationValues.Center,
        "right" => JustificationValues.Right,
        "justify" => JustificationValues.Both,
        _ => JustificationValues.Left,
    };

    private static SectionProperties EnsureBodySectionProperties(Body body)
    {
        var sectPr = body.Elements<SectionProperties>().LastOrDefault();
        if (sectPr is null)
        {
            sectPr = new SectionProperties();
            body.Append(sectPr);
        }
        return sectPr;
    }

    // w:sectPr children follow a schema sequence; insert pgSz/pgMar before the first later element.
    private static void InsertSectPrChild(SectionProperties sectPr, OpenXmlElement element, bool afterPageSize)
    {
        Type[] following = afterPageSize
            ? [typeof(PaperSource), typeof(PageBorders), typeof(LineNumberType), typeof(PageNumberType), typeof(Columns),
               typeof(FormProtection), typeof(VerticalTextAlignmentOnPage), typeof(NoEndnote), typeof(TitlePage),
               typeof(TextDirection), typeof(BiDi), typeof(GutterOnRight), typeof(DocGrid), typeof(PrinterSettingsReference)]
            : [typeof(PageMargin), typeof(PaperSource), typeof(PageBorders), typeof(LineNumberType), typeof(PageNumberType),
               typeof(Columns), typeof(FormProtection), typeof(VerticalTextAlignmentOnPage), typeof(NoEndnote),
               typeof(TitlePage), typeof(TextDirection), typeof(BiDi), typeof(GutterOnRight), typeof(DocGrid), typeof(PrinterSettingsReference)];
        var anchor = sectPr.ChildElements.FirstOrDefault(c => following.Contains(c.GetType()));
        if (anchor is not null)
        {
            sectPr.InsertBefore(element, anchor);
        }
        else
        {
            sectPr.Append(element);
        }
    }

    private static Paragraph BuildHeaderFooterParagraph(string text, bool pageNumber, string alignment)
    {
        var p = new Paragraph();
        p.Append(new ParagraphProperties(new Justification { Val = MapAlignment(alignment) }));
        var payload = text + (pageNumber && text.Length > 0 ? "\t" : "");
        if (payload.Length > 0)
        {
            var run = new Run();
            AppendText(run, payload);
            p.Append(run);
        }
        if (pageNumber)
        {
            p.Append(new SimpleField(new Run(new Text("1"))) { Instruction = " PAGE " });
        }
        return p;
    }

    /// <summary>
    /// Applies character attributes to [start, end) of the paragraph text. Direct runs are split
    /// at the range boundaries; text inside hyperlinks/fields counts toward offsets but is not
    /// reformatted (documented limitation).
    /// </summary>
    private static void ApplyCharFormat(Paragraph p, int start, int end, WordFormatSpec spec)
    {
        // Map every text-bearing element of direct runs to its global character offset.
        var tokens = new List<(Run Run, OpenXmlElement Element, int Offset, int Length)>();
        var offset = 0;
        foreach (var el in p.Descendants<OpenXmlElement>())
        {
            var len = el switch
            {
                Text t => t.Text.Length,
                TabChar or Break or CarriageReturn => 1,
                _ => 0,
            };
            if (len > 0 && el.Parent is Run r && ReferenceEquals(r.Parent, p))
            {
                tokens.Add((r, el, offset, len));
            }
            offset += len;
        }

        foreach (var group in tokens.GroupBy(t => t.Run))
        {
            var run = group.Key;
            var runTokens = group.ToList();
            if (!runTokens.Any(t => t.Offset < end && t.Offset + t.Length > start))
            {
                continue;
            }

            // Rebuild the run as segments; split Text nodes at the range boundaries.
            var segments = new List<(OpenXmlElement Content, bool Affected)>();
            var childOffset = runTokens[0].Offset;
            foreach (var child in run.ChildElements.Where(c => c is not RunProperties).ToList())
            {
                var len = child switch
                {
                    Text t => t.Text.Length,
                    TabChar or Break or CarriageReturn => 1,
                    _ => 0,
                };
                if (child is Text text && len > 0 && childOffset < end && childOffset + len > start)
                {
                    var localStart = Math.Max(0, start - childOffset);
                    var localEnd = Math.Min(len, end - childOffset);
                    if (localStart > 0)
                    {
                        segments.Add((NewText(text.Text[..localStart]), false));
                    }
                    segments.Add((NewText(text.Text[localStart..localEnd]), true));
                    if (localEnd < len)
                    {
                        segments.Add((NewText(text.Text[localEnd..]), false));
                    }
                }
                else
                {
                    var affected = len > 0 && childOffset >= start && childOffset + len <= end;
                    segments.Add((child.CloneNode(true), affected));
                }
                childOffset += len;
            }

            OpenXmlElement? previous = run;
            for (var i = 0; i < segments.Count;)
            {
                var affected = segments[i].Affected;
                var newRun = new Run();
                var props = run.RunProperties?.CloneNode(true) as RunProperties ?? new RunProperties();
                if (affected)
                {
                    ApplyCharProperties(props, spec);
                }
                if (props.ChildElements.Count > 0)
                {
                    newRun.Append(props);
                }
                while (i < segments.Count && segments[i].Affected == affected)
                {
                    newRun.Append(segments[i].Content);
                    i++;
                }
                previous = previous.InsertAfterSelf(newRun);
            }
            run.Remove();
        }
    }

    private static Text NewText(string value) => new(value) { Space = SpaceProcessingModeValues.Preserve };

    private static void ApplyCharProperties(RunProperties props, WordFormatSpec spec)
    {
        if (spec.Bold is { } bold)
        {
            props.RemoveAllChildren<Bold>();
            props.Append(new Bold { Val = bold });
        }
        if (spec.Italic is { } italic)
        {
            props.RemoveAllChildren<Italic>();
            props.Append(new Italic { Val = italic });
        }
        if (spec.Underline is { } underline)
        {
            props.RemoveAllChildren<Underline>();
            props.Append(new Underline { Val = underline ? UnderlineValues.Single : UnderlineValues.None });
        }
        if (spec.Size is { } size)
        {
            var halfPoints = ((int)Math.Round(size * 2)).ToString();
            props.RemoveAllChildren<FontSize>();
            props.RemoveAllChildren<FontSizeComplexScript>();
            props.Append(new FontSize { Val = halfPoints });
            props.Append(new FontSizeComplexScript { Val = halfPoints });
        }
        if (spec.Color is { } color)
        {
            props.RemoveAllChildren<Color>();
            props.Append(new Color { Val = color.ToUpperInvariant() });
        }
        if (spec.Font is { } font)
        {
            props.RemoveAllChildren<RunFonts>();
            props.Append(new RunFonts { Ascii = font, HighAnsi = font, EastAsia = font, ComplexScript = font });
        }
    }

    private static void ApplyParagraphFormat(Paragraph p, MainDocumentPart main, WordFormatSpec spec)
    {
        if (spec.Alignment is null && spec.Style is null && spec.SpaceBefore is null
            && spec.SpaceAfter is null && spec.LineSpacing is null && spec.List is null)
        {
            return;
        }

        var props = p.ParagraphProperties;
        if (props is null)
        {
            props = new ParagraphProperties();
            p.PrependChild(props);
        }

        if (spec.Alignment is not null)
        {
            props.RemoveAllChildren<Justification>();
            props.Append(new Justification { Val = MapAlignment(WordValidation.NormalizeAlignment(spec.Alignment)) });
        }
        if (spec.Style is not null)
        {
            var styleId = EnsureStyle(main, WordStyles.Resolve(spec.Style));
            props.RemoveAllChildren<ParagraphStyleId>();
            props.Append(new ParagraphStyleId { Val = styleId });
        }
        if (spec.SpaceBefore is not null || spec.SpaceAfter is not null || spec.LineSpacing is not null)
        {
            var spacing = props.GetFirstChild<SpacingBetweenLines>();
            if (spacing is null)
            {
                spacing = new SpacingBetweenLines();
                props.Append(spacing);
            }
            if (spec.SpaceBefore is { } before) { spacing.Before = ((int)Math.Round(before * 20)).ToString(); }
            if (spec.SpaceAfter is { } after) { spacing.After = ((int)Math.Round(after * 20)).ToString(); }
            if (spec.LineSpacing is { } multiple)
            {
                spacing.Line = ((int)Math.Round(240 * multiple)).ToString();
                spacing.LineRule = LineSpacingRuleValues.Auto;
            }
        }
        if (spec.List is not null)
        {
            props.RemoveAllChildren<NumberingProperties>();
            var list = WordValidation.NormalizeList(spec.List);
            if (list != "none")
            {
                var numId = EnsureNumbering(main, bullet: list == "bullet");
                props.Append(new NumberingProperties(
                    new NumberingLevelReference { Val = 0 },
                    new NumberingId { Val = numId }));
            }
        }
    }

    /// <summary>Basic single-level bullet/decimal list definitions, reused across calls.</summary>
    private static int EnsureNumbering(MainDocumentPart main, bool bullet)
    {
        var part = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>();
        part.Numbering ??= new Numbering();
        var numbering = part.Numbering;

        var format = bullet ? NumberFormatValues.Bullet : NumberFormatValues.Decimal;
        var levelText = bullet ? "\uF0B7" : "%1.";
        var abstractNum = numbering.Elements<AbstractNum>().FirstOrDefault(a =>
        {
            var level = a.Elements<Level>().FirstOrDefault(l => l.LevelIndex?.Value == 0);
            return level?.NumberingFormat?.Val?.Value == format && level.LevelText?.Val?.Value == levelText;
        });

        int abstractId;
        if (abstractNum is null)
        {
            abstractId = numbering.Elements<AbstractNum>().Select(a => a.AbstractNumberId?.Value ?? -1).DefaultIfEmpty(-1).Max() + 1;
            abstractNum = new AbstractNum { AbstractNumberId = abstractId };
            abstractNum.Append(new MultiLevelType { Val = MultiLevelValues.SingleLevel });
            var level = new Level { LevelIndex = 0 };
            level.Append(new StartNumberingValue { Val = 1 });
            level.Append(new NumberingFormat { Val = format });
            level.Append(new LevelText { Val = levelText });
            level.Append(new LevelJustification { Val = LevelJustificationValues.Left });
            if (bullet)
            {
                level.Append(new NumberingSymbolRunProperties(new RunFonts { Ascii = "Symbol", HighAnsi = "Symbol" }));
            }
            level.Append(new PreviousParagraphProperties(new Indentation { Left = "720", Hanging = "360" }));
            abstractNum.Append(level);

            var firstInstance = numbering.Elements<NumberingInstance>().FirstOrDefault();
            if (firstInstance is not null)
            {
                numbering.InsertBefore(abstractNum, firstInstance);
            }
            else
            {
                numbering.Append(abstractNum);
            }
        }
        else
        {
            abstractId = abstractNum.AbstractNumberId!.Value;
        }

        var instance = numbering.Elements<NumberingInstance>().FirstOrDefault(n => n.AbstractNumId?.Val?.Value == abstractId);
        if (instance is null)
        {
            var numId = numbering.Elements<NumberingInstance>().Select(n => n.NumberID?.Value ?? 0).DefaultIfEmpty(0).Max() + 1;
            instance = new NumberingInstance { NumberID = numId };
            instance.Append(new AbstractNumId { Val = abstractId });
            numbering.Append(instance);
        }

        part.Numbering.Save();
        return instance.NumberID!.Value;
    }

    private static string EnsureStyle(MainDocumentPart main, WordStyleEntry entry)
    {
        if (entry.Canonical == "Normal")
        {
            EnsureNormalStyle(main);
            return "Normal";
        }

        var part = main.StyleDefinitionsPart ?? main.AddNewPart<StyleDefinitionsPart>();
        part.Styles ??= new Styles();
        var existing = part.Styles.Elements<Style>()
            .FirstOrDefault(s => string.Equals(s.StyleName?.Val?.Value, entry.XmlName, StringComparison.OrdinalIgnoreCase));
        if (existing?.StyleId?.Value is { } id)
        {
            return id;
        }

        var style = new Style { Type = StyleValues.Paragraph, StyleId = entry.Canonical };
        style.Append(new StyleName { Val = entry.XmlName });
        style.Append(new BasedOn { Val = "Normal" });
        style.Append(new NextParagraphStyle { Val = "Normal" });
        if (entry.HeadingLevel > 0)
        {
            style.Append(new UIPriority { Val = 9 });
            style.Append(new OutlineLevel { Val = entry.HeadingLevel - 1 });
        }
        part.Styles.Append(style);
        return entry.Canonical;
    }

    // -----------------------------------------------------------------------
    // Stage 4.3: tables and images
    // -----------------------------------------------------------------------

    public CreateTableResult CreateTable(string path, string[][] data, int? paragraphIndex = null,
        bool hasHeader = false, string? style = null)
    {
        WordValidation.ValidateTableData(data);
        var tableStyle = WordValidation.NormalizeTableStyle(style);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;
        var paras = body.Elements<Paragraph>().ToList();
        WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);

        var table = BuildTable(data, hasHeader, tableStyle == "grid");
        InsertBodyElement(body, paras, paragraphIndex, table);
        EnsureParagraphAfterTable(body, table);

        main.Document.Save();
        var tableIndex = body.Elements<Table>().ToList().FindIndex(t => ReferenceEquals(t, table)) + 1;
        return new CreateTableResult(tableIndex, data.Length, data[0].Length);
    }

    public ReadTableResult ReadTable(string path, int tableIndex)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var body = GetMainPart(doc).Document!.Body!;
        var tables = body.Elements<Table>().ToList();
        WordValidation.ValidateTableIndex(tableIndex, tables.Count);

        var cells = tables[tableIndex - 1].Elements<TableRow>()
            .Select(row => row.Elements<TableCell>().Select(ReadCellText).ToArray())
            .ToArray();
        return new ReadTableResult(tableIndex, cells.Length, cells.Length == 0 ? 0 : cells.Max(r => r.Length), cells);
    }

    public WriteTableResult WriteTable(string path, int tableIndex, int? row = null, int? col = null,
        string? text = null, string[][]? appendRows = null)
    {
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var body = GetMainPart(doc).Document!.Body!;
        var tables = body.Elements<Table>().ToList();
        WordValidation.ValidateTableIndex(tableIndex, tables.Count);
        var table = tables[tableIndex - 1];
        var rows = table.Elements<TableRow>().ToList();
        var columns = rows.Count == 0 ? 0 : rows[0].Elements<TableCell>().Count();
        WordValidation.ValidateWriteTable(row, col, text, appendRows, rows.Count, columns);

        int appended = 0;
        if (appendRows is not null)
        {
            foreach (var cells in appendRows)
            {
                table.Append(BuildTableRow(cells, bold: false, header: false));
            }
            appended = appendRows.Length;
        }
        else
        {
            var targetRow = rows[row!.Value - 1];
            var cells = targetRow.Elements<TableCell>().ToList();
            if (col > cells.Count)
            {
                throw OfficeMcpException.InvalidData($"col {col} вне диапазона: в строке {row} {cells.Count} ячеек.");
            }
            SetCellText(cells[col!.Value - 1], text!);
        }

        GetMainPart(doc).Document!.Save();
        var newRows = table.Elements<TableRow>().ToList();
        return new WriteTableResult(tableIndex, newRows.Count,
            newRows.Count == 0 ? 0 : newRows[0].Elements<TableCell>().Count(),
            appendRows is not null ? "appendRows" : "cell", row, col, appended);
    }

    public InsertImageResult InsertImage(string path, string imagePath, int? paragraphIndex = null,
        double? width = null, double? height = null)
    {
        WordValidation.ValidateImageDimensions(width, height);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);
        var imageFull = ValidateImageFile(imagePath);
        var bytes = File.ReadAllBytes(imageFull);
        var image = WordImages.Detect(bytes);
        var (w, h) = WordImages.TargetPoints(image, width, height);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;
        var paras = body.Elements<Paragraph>().ToList();
        WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);

        var partType = image.Format switch
        {
            "png" => ImagePartType.Png,
            "jpeg" => ImagePartType.Jpeg,
            "gif" => ImagePartType.Gif,
            _ => ImagePartType.Bmp,
        };
        var imagePart = main.AddImagePart(partType);
        using (var stream = new MemoryStream(bytes))
        {
            imagePart.FeedData(stream);
        }
        var relId = main.GetIdOfPart(imagePart);

        var paragraph = BuildImageParagraph(relId, Path.GetFileName(imageFull), w, h, body);
        InsertBodyElement(body, paras, paragraphIndex, paragraph);

        main.Document.Save();
        var newIndex = body.Elements<Paragraph>().ToList().FindIndex(p => ReferenceEquals(p, paragraph)) + 1;
        return new InsertImageResult(newIndex, w, h);
    }

    private string ValidateImageFile(string imagePath)
    {
        var full = paths.ValidateFilePath(imagePath);
        if (!File.Exists(full))
        {
            throw new OfficeMcpException(OfficeErrorCode.FileNotFound, $"Файл изображения '{full}' не найден.");
        }
        return full;
    }

    private static Table BuildTable(string[][] data, bool hasHeader, bool grid)
    {
        var columns = data[0].Length;
        var props = new TableProperties(new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" });
        if (grid)
        {
            props.Append(new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4 },
                new LeftBorder { Val = BorderValues.Single, Size = 4 },
                new BottomBorder { Val = BorderValues.Single, Size = 4 },
                new RightBorder { Val = BorderValues.Single, Size = 4 },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4 }));
        }

        var table = new Table(props);
        var gridWidth = (9355 / columns).ToString();
        table.Append(new TableGrid(Enumerable.Range(0, columns).Select(_ => new GridColumn { Width = gridWidth })));
        for (var r = 0; r < data.Length; r++)
        {
            table.Append(BuildTableRow(data[r], bold: hasHeader && r == 0, header: hasHeader && r == 0));
        }
        return table;
    }

    private static TableRow BuildTableRow(string[] cells, bool bold, bool header)
    {
        var row = new TableRow();
        if (header)
        {
            row.Append(new TableRowProperties(new TableHeader()));
        }
        foreach (var text in cells)
        {
            row.Append(new TableCell(
                new TableCellProperties(new TableCellWidth { Type = TableWidthUnitValues.Auto, Width = "0" }),
                BuildCellParagraph(text ?? "", bold)));
        }
        return row;
    }

    private static Paragraph BuildCellParagraph(string text, bool bold)
    {
        var run = new Run();
        if (bold)
        {
            run.Append(new RunProperties(new Bold()));
        }
        AppendText(run, text);
        return new Paragraph(run);
    }

    private static string ReadCellText(TableCell cell) =>
        string.Join("\n", cell.Elements<Paragraph>().Select(ExtractText));

    private static void SetCellText(TableCell cell, string text)
    {
        var paragraphs = cell.Elements<Paragraph>().ToList();
        if (paragraphs.Count == 0)
        {
            cell.Append(BuildCellParagraph(text, bold: false));
            return;
        }
        // Same semantics as replace_text: the first run's formatting is kept.
        RebuildParagraphText(paragraphs[0], text);
        foreach (var extra in paragraphs.Skip(1))
        {
            extra.Remove();
        }
    }

    private static void InsertBodyElement(Body body, List<Paragraph> paras, int? paragraphIndex, OpenXmlElement element)
    {
        if (paragraphIndex is { } index)
        {
            body.InsertAfter(element, paras[index - 1]);
        }
        else
        {
            var sectPr = body.Elements<SectionProperties>().FirstOrDefault();
            if (sectPr is not null)
            {
                body.InsertBefore(element, sectPr);
            }
            else
            {
                body.Append(element);
            }
        }
    }

    /// <summary>Word requires a paragraph after a table at the body end or before another table.</summary>
    private static void EnsureParagraphAfterTable(Body body, Table table)
    {
        var next = table.NextSibling();
        if (next is null)
        {
            body.Append(new Paragraph());
        }
        else if (next is SectionProperties or Table)
        {
            body.InsertBefore(new Paragraph(), next);
        }
    }

    private static Paragraph BuildImageParagraph(string relId, string name, double widthPoints, double heightPoints, Body body)
    {
        long cx = (long)(widthPoints * 12700), cy = (long)(heightPoints * 12700);
        var docPrId = body.Descendants<DWG.DocProperties>()
            .Select(d => d.Id?.Value ?? 0u).DefaultIfEmpty(0u).Max() + 1;

        var drawing = new Drawing(
            new DWG.Inline(
                new DWG.Extent { Cx = cx, Cy = cy },
                new DWG.DocProperties { Id = docPrId, Name = name },
                new DW.Graphic(
                    new DW.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = 0, Name = name },
                                new PIC.NonVisualPictureDrawingProperties(
                                    new DW.PictureLocks { NoChangeAspect = true })),
                            new PIC.BlipFill(
                                new DW.Blip { Embed = relId },
                                new DW.Stretch(new DW.FillRectangle())),
                            new PIC.ShapeProperties(
                                new DW.Transform2D(
                                    new DW.Offset { X = 0, Y = 0 },
                                    new DW.Extents { Cx = cx, Cy = cy }),
                                new DW.PresetGeometry(new DW.AdjustValueList())
                                    { Preset = DW.ShapeTypeValues.Rectangle }))
                    ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })
            )
            { DistanceFromTop = 0, DistanceFromBottom = 0, DistanceFromLeft = 0, DistanceFromRight = 0 });

        return new Paragraph(new Run(drawing));
    }

    // -----------------------------------------------------------------------
    // Stage 4.5: metadata and comments
    // -----------------------------------------------------------------------

    private const string CustomPropertyFormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";
    private const string DefaultCommentAuthor = "OfficeDotNetMCP";

    public WordDocumentProperties GetProperties(string path)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        return ReadProperties(doc);
    }

    public WordDocumentProperties SetProperties(string path, WordPropertiesSpec spec)
    {
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);
        if (spec.Custom is not null)
        {
            foreach (var name in spec.Custom.Keys)
            {
                DocumentPropertyValues.ValidateName(name);
            }
        }

        using var doc = OpenWrite(full);
        var core = doc.PackageProperties;
        if (spec.Title is not null) core.Title = DocumentPropertyValues.NormalizeString(spec.Title);
        if (spec.Subject is not null) core.Subject = DocumentPropertyValues.NormalizeString(spec.Subject);
        if (spec.Author is not null) core.Creator = DocumentPropertyValues.NormalizeString(spec.Author);
        if (spec.Keywords is not null) core.Keywords = DocumentPropertyValues.NormalizeString(spec.Keywords);
        if (spec.Description is not null) core.Description = DocumentPropertyValues.NormalizeString(spec.Description);
        if (spec.Category is not null) core.Category = DocumentPropertyValues.NormalizeString(spec.Category);

        if (spec.Company is not null || spec.Manager is not null)
        {
            SetAppProperties(doc, spec.Company, spec.Manager);
        }

        if (spec.Custom is { Count: > 0 })
        {
            SetCustomProperties(doc, spec.Custom);
        }

        return ReadProperties(doc);
    }

    private static WordDocumentProperties ReadProperties(WordprocessingDocument doc)
    {
        var core = doc.PackageProperties;
        var app = doc.ExtendedFilePropertiesPart?.Properties;

        var custom = new Dictionary<string, object?>();
        if (doc.CustomFilePropertiesPart?.Properties is { } customProps)
        {
            foreach (var property in customProps.Elements<Cp.CustomDocumentProperty>())
            {
                if (property.Name?.Value is { } name)
                {
                    custom[name] = ReadCustomValue(property);
                }
            }
        }

        return new WordDocumentProperties(
            DocumentPropertyValues.NormalizeString(core.Title),
            DocumentPropertyValues.NormalizeString(core.Subject),
            DocumentPropertyValues.NormalizeString(core.Creator),
            DocumentPropertyValues.NormalizeString(core.Keywords),
            DocumentPropertyValues.NormalizeString(core.Description),
            DocumentPropertyValues.NormalizeString(core.Category),
            DocumentPropertyValues.NormalizeString(app?.Company?.Text),
            DocumentPropertyValues.NormalizeString(app?.Manager?.Text),
            DocumentPropertyValues.NormalizeString(core.LastModifiedBy),
            core.Created is { } created ? DocumentPropertyValues.ToIso(created) : null,
            core.Modified is { } modified ? DocumentPropertyValues.ToIso(modified) : null,
            custom);
    }

    private static void SetAppProperties(WordprocessingDocument doc, string? company, string? manager)
    {
        var part = doc.ExtendedFilePropertiesPart ?? doc.AddExtendedFilePropertiesPart();
        part.Properties ??= new Ap.Properties();
        var props = part.Properties;

        // Schema order: Manager before Company, both before the statistical/application elements.
        if (manager is not null)
        {
            SetAppValue<Ap.Manager>(props, manager,
                typeof(Ap.Company), typeof(Ap.Pages), typeof(Ap.Words), typeof(Ap.Characters),
                typeof(Ap.PresentationFormat), typeof(Ap.Lines), typeof(Ap.Paragraphs), typeof(Ap.Slides),
                typeof(Ap.Notes), typeof(Ap.TotalTime), typeof(Ap.HiddenSlides), typeof(Ap.MultimediaClips),
                typeof(Ap.ScaleCrop), typeof(Ap.HeadingPairs), typeof(Ap.TitlesOfParts), typeof(Ap.LinksUpToDate),
                typeof(Ap.CharactersWithSpaces), typeof(Ap.SharedDocument), typeof(Ap.HyperlinkBase), typeof(Ap.HyperlinkList),
                typeof(Ap.HyperlinksChanged), typeof(Ap.DigitalSignature), typeof(Ap.Application), typeof(Ap.ApplicationVersion),
                typeof(Ap.DocumentSecurity));
        }

        if (company is not null)
        {
            SetAppValue<Ap.Company>(props, company,
                typeof(Ap.Pages), typeof(Ap.Words), typeof(Ap.Characters), typeof(Ap.PresentationFormat),
                typeof(Ap.Lines), typeof(Ap.Paragraphs), typeof(Ap.Slides), typeof(Ap.Notes), typeof(Ap.TotalTime),
                typeof(Ap.HiddenSlides), typeof(Ap.MultimediaClips), typeof(Ap.ScaleCrop), typeof(Ap.HeadingPairs),
                typeof(Ap.TitlesOfParts), typeof(Ap.LinksUpToDate), typeof(Ap.CharactersWithSpaces),
                typeof(Ap.SharedDocument), typeof(Ap.HyperlinkBase), typeof(Ap.HyperlinkList), typeof(Ap.HyperlinksChanged),
                typeof(Ap.DigitalSignature), typeof(Ap.Application), typeof(Ap.ApplicationVersion), typeof(Ap.DocumentSecurity));
        }
    }

    private static void SetAppValue<T>(Ap.Properties props, string value, params Type[] successors)
        where T : OpenXmlLeafTextElement, new()
    {
        var existing = props.GetFirstChild<T>();
        var normalized = DocumentPropertyValues.NormalizeString(value);
        if (normalized is null)
        {
            existing?.Remove();
            return;
        }

        if (existing is not null)
        {
            existing.Text = normalized;
            return;
        }

        var element = new T { Text = normalized };
        var anchor = FirstChildAfter(props, successors);
        if (anchor is null)
        {
            props.AppendChild(element);
        }
        else
        {
            props.InsertBefore(element, anchor);
        }
    }

    private static OpenXmlElement? FirstChildAfter(OpenXmlElement parent, params Type[] types) =>
        parent.ChildElements.FirstOrDefault(c => types.Contains(c.GetType()));

    private static void SetCustomProperties(WordprocessingDocument doc, IReadOnlyDictionary<string, JsonElement> custom)
    {
        var part = doc.CustomFilePropertiesPart;
        foreach (var (name, jsonValue) in custom)
        {
            var value = DocumentPropertyValues.FromJson(name, jsonValue);
            part ??= doc.AddCustomFilePropertiesPart();
            part.Properties ??= new Cp.Properties();
            var props = part.Properties;

            var existing = props.Elements<Cp.CustomDocumentProperty>()
                .FirstOrDefault(p => string.Equals(p.Name?.Value, name, StringComparison.Ordinal));

            if (value is null)
            {
                existing?.Remove();
                continue;
            }

            if (existing is not null)
            {
                existing.RemoveAllChildren();
                existing.AppendChild(BuildCustomValue(value));
            }
            else
            {
                var nextId = props.Elements<Cp.CustomDocumentProperty>()
                    .Select(p => p.PropertyId?.Value ?? 1).DefaultIfEmpty(1).Max() + 1;
                props.AppendChild(new Cp.CustomDocumentProperty(BuildCustomValue(value))
                {
                    FormatId = CustomPropertyFormatId,
                    PropertyId = nextId,
                    Name = name,
                });
            }
        }

        if (part is not null && !(part.Properties?.Elements<Cp.CustomDocumentProperty>().Any() ?? false))
        {
            doc.DeletePart(part);
        }
    }

    private static OpenXmlElement BuildCustomValue(object value) => value switch
    {
        string s => new Vt.VTLPWSTR { Text = s },
        bool b => new Vt.VTBool { Text = b ? "true" : "false" },
        int i => new Vt.VTInt32 { Text = i.ToString(CultureInfo.InvariantCulture) },
        double d => new Vt.VTDouble { Text = d.ToString("R", CultureInfo.InvariantCulture) },
        _ => throw OfficeMcpException.InvalidData("неподдерживаемый тип свойства"),
    };

    private static object? ReadCustomValue(Cp.CustomDocumentProperty property) => property.FirstChild switch
    {
        Vt.VTLPWSTR s => DocumentPropertyValues.NormalizeString(s.Text),
        Vt.VTLPSTR s => DocumentPropertyValues.NormalizeString(s.Text),
        Vt.VTBString s => DocumentPropertyValues.NormalizeString(s.Text),
        Vt.VTBool b => b.Text is "true" or "1",
        Vt.VTFileTime f => ReadDateText(f.Text),
        Vt.VTDate v => ReadDateText(v.Text),
        Vt.VTInt32 i => ReadNumberText(i.Text),
        Vt.VTInteger i => ReadNumberText(i.Text),
        Vt.VTDouble r => ReadNumberText(r.Text),
        Vt.VTFloat r => ReadNumberText(r.Text),
        _ => DocumentPropertyValues.NormalizeString(property.InnerText),
    };

    private static object? ReadDateText(string? text) =>
        DocumentPropertyValues.ParseIso(text) is { } date ? DocumentPropertyValues.ToIso(date) : text;

    private static object? ReadNumberText(string? text)
    {
        if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var i))
        {
            return i;
        }

        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : text;
    }

    public WordCommentInfo[] GetComments(string path, int? paragraphIndex = null)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var main = GetMainPart(doc);
        var paras = main.Document!.Body!.Elements<Paragraph>().ToList();
        WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);

        var commentsPart = main.WordprocessingCommentsPart;
        if (commentsPart?.Comments is null)
        {
            return [];
        }

        var anchors = new Dictionary<string, (int Index, int Start, int End)>();
        for (var i = 0; i < paras.Count; i++)
        {
            foreach (var (id, start, end) in ParagraphCommentAnchors(paras[i]))
            {
                anchors[id] = (i + 1, start, end);
            }
        }

        var result = new List<WordCommentInfo>();
        foreach (var comment in commentsPart.Comments.Elements<Comment>())
        {
            if (comment.Id?.Value is not { } id || !anchors.TryGetValue(id, out var anchor) || anchor.End < 0)
            {
                continue;
            }
            if (paragraphIndex is not null && anchor.Index != paragraphIndex)
            {
                continue;
            }
            if (!int.TryParse(id, out var numericId))
            {
                continue;
            }

            var text = string.Join("\n", comment.Elements<Paragraph>().Select(ExtractText));
            var date = comment.Date?.Value is { } d ? DocumentPropertyValues.ToIso(d) : null;
            result.Add(new WordCommentInfo(numericId, anchor.Index, anchor.Start, anchor.End,
                comment.Author?.Value ?? "", date, text));
        }

        return [.. result.OrderBy(c => c.ParagraphIndex).ThenBy(c => c.CharStart)];
    }

    public WordCommentResult SetComment(string path, int? paragraphIndex, int? charStart, int? charEnd,
        string? text, string? author = null, int? commentId = null)
    {
        WordValidation.ValidateCommentSpec(paragraphIndex, text, commentId);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        using var doc = OpenWrite(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;

        if (commentId is { } deleteId)
        {
            if (RemoveCommentById(main, deleteId.ToString(CultureInfo.InvariantCulture)))
            {
                main.Document.Save();
            }
            return new WordCommentResult(null, false);
        }

        var paras = body.Elements<Paragraph>().ToList();
        WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);
        var p = paras[paragraphIndex!.Value - 1];
        var textLength = ExtractText(p).Length;
        var start = charStart ?? 0;
        var end = charEnd ?? textLength;
        WordValidation.ValidateCommentRange(start, end, textLength);

        // Replace semantics: drop comments anchored to exactly this range first.
        var replaced = false;
        foreach (var (id, s, e) in ParagraphCommentAnchors(p).Where(a => a.Start == start && a.End == end).ToList())
        {
            replaced |= RemoveCommentById(main, id);
        }

        if (string.IsNullOrEmpty(text))
        {
            if (replaced)
            {
                main.Document.Save();
            }
            return new WordCommentResult(null, false);
        }

        var part = main.WordprocessingCommentsPart ?? main.AddNewPart<WordprocessingCommentsPart>();
        part.Comments ??= new Comments();
        var nextId = part.Comments.Elements<Comment>()
            .Select(c => int.TryParse(c.Id?.Value, out var n) ? n : 0).DefaultIfEmpty(0).Max() + 1;
        var idStr = nextId.ToString(CultureInfo.InvariantCulture);

        var authorName = string.IsNullOrEmpty(author) ? DefaultCommentAuthor : author;
        var comment = new Comment
        {
            Id = idStr,
            Author = authorName,
            Date = DateTime.UtcNow,
            Initials = InitialsOf(authorName),
        };
        foreach (var line in text!.Split('\n'))
        {
            var run = new Run();
            AppendText(run, line);
            comment.Append(new Paragraph(run));
        }
        part.Comments.Append(comment);
        part.Comments.Save();

        InsertCommentMarkers(p, start, end, idStr);
        main.Document.Save();
        return new WordCommentResult(nextId, true);
    }

    private static string InitialsOf(string author)
    {
        var parts = author.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return string.Concat(parts.Take(3).Select(w => char.ToUpperInvariant(w[0])));
    }

    /// <summary>Comment id -> (start, end) char offsets within one paragraph; end is -1 when unpaired.</summary>
    private static List<(string Id, int Start, int End)> ParagraphCommentAnchors(Paragraph p)
    {
        var starts = new Dictionary<string, int>();
        var result = new List<(string, int, int)>();
        var offset = 0;
        foreach (var el in p.Descendants<OpenXmlElement>())
        {
            switch (el)
            {
                case CommentRangeStart crs when crs.Id?.Value is { } sid:
                    starts[sid] = offset;
                    break;
                case CommentRangeEnd cre when cre.Id?.Value is { } eid:
                    result.Add((eid, starts.TryGetValue(eid, out var s) ? s : -1, offset));
                    break;
                case Text t:
                    offset += t.Text.Length;
                    break;
                case TabChar or Break or CarriageReturn:
                    offset += 1;
                    break;
            }
        }
        foreach (var (id, s) in starts)
        {
            if (!result.Any(r => r.Item1 == id))
            {
                result.Add((id, s, -1));
            }
        }
        return result;
    }

    private static bool RemoveCommentById(MainDocumentPart main, string id)
    {
        var body = main.Document!.Body!;
        var found = false;
        foreach (var el in body.Descendants<CommentRangeStart>().Where(c => c.Id?.Value == id).ToList())
        {
            el.Remove();
            found = true;
        }
        foreach (var el in body.Descendants<CommentRangeEnd>().Where(c => c.Id?.Value == id).ToList())
        {
            el.Remove();
            found = true;
        }
        foreach (var cr in body.Descendants<CommentReference>().Where(c => c.Id?.Value == id).ToList())
        {
            var run = cr.Parent as Run;
            cr.Remove();
            if (run is not null && !run.ChildElements.Any(c => c is Text or TabChar or Break or CarriageReturn or Drawing))
            {
                run.Remove();
            }
            found = true;
        }

        var part = main.WordprocessingCommentsPart;
        var comment = part?.Comments?.Elements<Comment>().FirstOrDefault(c => c.Id?.Value == id);
        if (comment is not null)
        {
            comment.Remove();
            found = true;
        }
        if (part is not null && !(part.Comments?.Elements<Comment>().Any() ?? false))
        {
            main.DeletePart(part);
        }
        else
        {
            part?.Comments?.Save();
        }
        return found;
    }

    private static void InsertCommentMarkers(Paragraph p, int start, int end, string id)
    {
        // Insert the end marker first so the start offset (always <= end) stays valid.
        var endMarker = InsertCommentMarker(p, end, new CommentRangeEnd { Id = id });
        endMarker.InsertAfterSelf(new Run(new CommentReference { Id = id }));
        InsertCommentMarker(p, start, new CommentRangeStart { Id = id });
    }

    private static OpenXmlElement InsertCommentMarker(Paragraph p, int pos, OpenXmlElement marker)
    {
        var offset = 0;
        Run? lastRun = null;
        foreach (var el in p.Descendants<OpenXmlElement>())
        {
            var len = el switch
            {
                Text t => t.Text.Length,
                TabChar or Break or CarriageReturn => 1,
                _ => 0,
            };
            if (len == 0)
            {
                continue;
            }

            var run = el.Ancestors<Run>().First();
            if (offset == pos)
            {
                var firstContent = run.ChildElements.FirstOrDefault(c => c is not RunProperties);
                if (!ReferenceEquals(firstContent, el))
                {
                    run = SplitRunBefore(run, el);
                }
                return run.InsertBeforeSelf(marker);
            }
            if (offset < pos && pos < offset + len)
            {
                SplitRunAfterText(run, (Text)el, pos - offset);
                return run.InsertAfterSelf(marker);
            }

            offset += len;
            lastRun = run;
        }

        if (lastRun is not null)
        {
            return lastRun.InsertAfterSelf(marker);
        }
        if (p.ParagraphProperties is { } pp)
        {
            return pp.InsertAfterSelf(marker);
        }
        return p.PrependChild(marker);
    }

    private static Run SplitRunBefore(Run run, OpenXmlElement child)
    {
        var tail = new Run();
        if (run.RunProperties is { } rp)
        {
            tail.Append(rp.CloneNode(true));
        }
        var current = child;
        while (current is not null)
        {
            var next = current.NextSibling();
            current.Remove();
            tail.Append(current);
            current = next;
        }
        run.InsertAfterSelf(tail);
        return tail;
    }

    private static Run SplitRunAfterText(Run run, Text text, int localOffset)
    {
        var tail = new Run();
        if (run.RunProperties is { } rp)
        {
            tail.Append(rp.CloneNode(true));
        }
        var after = text.NextSibling();
        while (after is not null)
        {
            var next = after.NextSibling();
            after.Remove();
            tail.Append(after);
            after = next;
        }
        tail.Append(NewText(text.Text[localOffset..]));
        text.Text = text.Text[..localOffset];
        text.Space = SpaceProcessingModeValues.Preserve;
        run.InsertAfterSelf(tail);
        return tail;
    }
}
