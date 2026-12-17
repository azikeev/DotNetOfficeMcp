using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>Formatting, headers/footers, page setup, styles and numbering.</summary>
public sealed partial class OpenXmlDocumentService
{
    // -----------------------------------------------------------------------
    // Stage 4.2: formatting, headers/footers, page setup
    // -----------------------------------------------------------------------

    public FormatResult SetFormat(string path, int paragraphIndex, int? charStart, int? charEnd, WordFormatSpec spec)
    {
        WordValidation.ValidateFormatSpec(spec, charStart, charEnd);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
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
        }, word: true);
    }

    public HeaderFooterResult SetHeaderFooter(string path, string part, string text = "",
        bool pageNumber = false, string? alignment = null)
    {
        var kind = WordValidation.NormalizeHeaderFooterPart(part);
        var align = WordValidation.NormalizeAlignment(alignment);
        text ??= "";
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var sectPr = EnsureBodySectionProperties(main.Document!.Body!);

            if (kind == "header")
            {
                var reference = sectPr.Elements<HeaderReference>().FirstOrDefault(r => r.Type?.Value == HeaderFooterValues.Default);
                HeaderPart? headerPart = reference?.Id?.Value is { } id ? main.GetPartById(id) as HeaderPart : null;
                if (headerPart is null)
                {
                    headerPart = main.AddNewPart<HeaderPart>();
                    InsertHeaderFooterReference(sectPr, new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(headerPart) });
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
                    InsertHeaderFooterReference(sectPr, new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) });
                }
                footerPart.Footer = new Footer(BuildHeaderFooterParagraph(text, pageNumber, align));
                footerPart.Footer.Save();
            }

            main.Document.Save();
            return new HeaderFooterResult(kind, text, pageNumber, align);
        }, word: true);
    }

    public PageSetupResult SetPageSetup(string path, WordPageSetupSpec spec)
    {
        WordValidation.ValidatePageSetup(spec);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var sectPr = EnsureBodySectionProperties(main.Document!.Body!);

            var pageSize = sectPr.GetFirstChild<PageSize>();
            if (pageSize is null)
            {
                pageSize = new PageSize { Width = 11906, Height = 16838 };
                InsertSectPrChild(sectPr, pageSize, afterPageSize: false);
            }
            // The schema allows pgSz with missing sizes; fall back to A4 defaults per axis.
            pageSize.Width ??= 11906u;
            pageSize.Height ??= 16838u;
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
        }, word: true);
    }

    internal static PageSetupResult ReadPageSetup(PageSize pageSize, PageMargin margin) => new(
        pageSize.Orient?.Value == PageOrientationValues.Landscape ? "landscape" : "portrait",
        WordPageSizes.NameFromDimensions(pageSize.Width ?? 11906u, pageSize.Height ?? 16838u),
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
        if (spec.KeepWithNext is not null) { names.Add("keepWithNext"); }
        if (spec.KeepTogether is not null) { names.Add("keepTogether"); }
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

    // w:sectPr requires header/footer references before page-setup content; headers precede footers.
    private static void InsertHeaderFooterReference(SectionProperties sectPr, OpenXmlElement reference)
    {
        var anchor = reference is HeaderReference
            ? sectPr.ChildElements.FirstOrDefault(c => c is not HeaderReference)
            : sectPr.ChildElements.FirstOrDefault(c => c is not HeaderReference and not FooterReference);
        if (anchor is not null)
        {
            sectPr.InsertBefore(reference, anchor);
        }
        else
        {
            sectPr.Append(reference);
        }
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
        foreach (var el in OwnNodes(p))
        {
            var len = TokenLength(el);
            // Formatting still applies only to direct runs (field/hyperlink content keeps its
            // documented limitation), but offsets use the shared own-node surface.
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
                var len = TokenLength(child);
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
        // Typed property setters insert each element at its CT_RPr schema position.
        if (spec.Bold is { } bold)
        {
            props.Bold = new Bold { Val = bold };
        }
        if (spec.Italic is { } italic)
        {
            props.Italic = new Italic { Val = italic };
        }
        if (spec.Underline is { } underline)
        {
            props.Underline = new Underline { Val = underline ? UnderlineValues.Single : UnderlineValues.None };
        }
        if (spec.Size is { } size)
        {
            var halfPoints = ((int)Math.Round(size * 2)).ToString();
            props.FontSize = new FontSize { Val = halfPoints };
            props.FontSizeComplexScript = new FontSizeComplexScript { Val = halfPoints };
        }
        if (spec.Color is { } color)
        {
            props.Color = new Color { Val = color.ToUpperInvariant() };
        }
        if (spec.Font is { } font)
        {
            props.RunFonts = new RunFonts { Ascii = font, HighAnsi = font, EastAsia = font, ComplexScript = font };
        }
    }

    private static void ApplyParagraphFormat(Paragraph p, MainDocumentPart main, WordFormatSpec spec)
    {
        if (spec.Alignment is null && spec.Style is null && spec.SpaceBefore is null
            && spec.SpaceAfter is null && spec.LineSpacing is null && spec.List is null
            && spec.KeepWithNext is null && spec.KeepTogether is null)
        {
            return;
        }

        var props = p.ParagraphProperties;
        if (props is null)
        {
            props = new ParagraphProperties();
            p.PrependChild(props);
        }

        // Typed property setters insert each element at its CT_PPr schema position.
        if (spec.Alignment is not null)
        {
            props.Justification = new Justification { Val = MapAlignment(WordValidation.NormalizeAlignment(spec.Alignment)) };
        }
        if (spec.Style is not null)
        {
            var styleId = EnsureStyle(main, WordStyles.Resolve(spec.Style));
            props.ParagraphStyleId = new ParagraphStyleId { Val = styleId };
        }
        if (spec.SpaceBefore is not null || spec.SpaceAfter is not null || spec.LineSpacing is not null)
        {
            var spacing = props.SpacingBetweenLines;
            if (spacing is null)
            {
                spacing = new SpacingBetweenLines();
                props.SpacingBetweenLines = spacing;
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
            props.NumberingProperties = null;
            var list = WordValidation.NormalizeList(spec.List);
            if (list != "none")
            {
                var numId = EnsureNumbering(main, bullet: list == "bullet");
                props.NumberingProperties = new NumberingProperties(
                    new NumberingLevelReference { Val = 0 },
                    new NumberingId { Val = numId });
            }
        }
        // Explicit Val=false overrides keep flags inherited from the style (e.g. Heading1).
        if (spec.KeepWithNext is { } keepNext)
        {
            props.KeepNext = new KeepNext { Val = keepNext };
        }
        if (spec.KeepTogether is { } keepLines)
        {
            props.KeepLines = new KeepLines { Val = keepLines };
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
            level.Append(new PreviousParagraphProperties(new Indentation { Left = "720", Hanging = "360" }));
            if (bullet)
            {
                level.Append(new NumberingSymbolRunProperties(new RunFonts { Ascii = "Symbol", HighAnsi = "Symbol" }));
            }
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
            style.Append(new StyleParagraphProperties(new OutlineLevel { Val = entry.HeadingLevel - 1 }));
        }
        part.Styles.Append(style);
        return entry.Canonical;
    }
}
