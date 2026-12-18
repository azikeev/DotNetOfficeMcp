using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// File-mode stylesheet engine for stage 3.4. Ensures a valid minimal stylesheet exists (CreateWorkbook
/// does not create one), then clones/dedupes fonts, fills, borders and cell formats so that applying a
/// format preserves the cell's other attributes. Number formats use the built-in id map or custom ids
/// &gt;= 164; conditional cell_is rules use differential formats (dxfs).
/// </summary>
internal sealed class StylesheetEditor
{
    private readonly Stylesheet styles;
    private readonly CellFormat[] sourceFormats;
    private readonly Font[] sourceFonts;
    private readonly Border[] sourceBorders;

    public StylesheetEditor(WorkbookPart workbookPart)
    {
        var part = workbookPart.WorkbookStylesPart ?? workbookPart.AddNewPart<WorkbookStylesPart>();
        if (part.Stylesheet is null)
        {
            part.Stylesheet = new Stylesheet(
                new Fonts(new Font()) { Count = 1 },
                new Fills(
                    new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2 },
                new Borders(new Border()) { Count = 1 },
                new CellStyleFormats(new CellFormat()) { Count = 1 },
                new CellFormats(new CellFormat()) { Count = 1 },
                new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });
        }

        styles = part.Stylesheet;
        styles.Fonts ??= new Fonts(new Font()) { Count = 1 };
        styles.Fills ??= new Fills(
            new Fill(new PatternFill { PatternType = PatternValues.None }),
            new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2 };
        styles.Borders ??= new Borders(new Border()) { Count = 1 };
        styles.CellStyleFormats ??= new CellStyleFormats(new CellFormat()) { Count = 1 };
        styles.CellFormats ??= new CellFormats(new CellFormat()) { Count = 1 };
        styles.CellStyles ??= new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 };
        // Appending new styles must not make an invalid reference in a later cell valid.
        sourceFormats = styles.CellFormats.Elements<CellFormat>().ToArray();
        sourceFonts = styles.Fonts.Elements<Font>().ToArray();
        sourceBorders = styles.Borders.Elements<Border>().ToArray();
    }

    /// <summary>Applies a number format code to a clone of the current cell format; returns the new xf index.</summary>
    public uint ApplyNumberFormat(uint? currentXf, string code)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            throw OfficeMcpException.InvalidData("код числового формата пуст");
        }

        var xf = CloneXf(currentXf);
        xf.NumberFormatId = ResolveNumberFormat(code);
        xf.ApplyNumberFormat = true;
        return DedupeXf(xf);
    }

    /// <summary>Applies font/fill/border/alignment attributes to a clone of the current cell format.</summary>
    public uint ApplyFormat(uint? currentXf, CellFormatSpec spec)
    {
        var xf = CloneXf(currentXf);

        var touchesFont = spec.Bold is not null || spec.Italic is not null || spec.Underline is not null
            || spec.FontName is not null || spec.FontSize is not null || spec.FontColor is not null;
        if (touchesFont)
        {
            var baseFont = SourceStyle(sourceFonts, xf.FontId?.Value ?? 0u, "fontId");
            xf.FontId = DedupeFont(BuildFont(baseFont, spec));
            xf.ApplyFont = true;
        }

        if (spec.FillColor is not null)
        {
            var fill = new Fill(new PatternFill
            {
                PatternType = PatternValues.Solid,
                ForegroundColor = new ForegroundColor { Rgb = ExcelColor.ToArgb(spec.FillColor) },
                BackgroundColor = new BackgroundColor { Indexed = 64U },
            });
            xf.FillId = DedupeFill(fill);
            xf.ApplyFill = true;
        }

        if (spec.BorderStyle is not null)
        {
            var baseBorder = SourceStyle(sourceBorders, xf.BorderId?.Value ?? 0u, "borderId");
            xf.BorderId = DedupeBorder(BuildBorder(baseBorder, spec.BorderStyle, spec.BorderColor));
            xf.ApplyBorder = true;
        }

        if (spec.Horizontal is not null || spec.Vertical is not null || spec.WrapText is not null)
        {
            var alignment = xf.Alignment is not null
                ? (Alignment)xf.Alignment.CloneNode(true)
                : new Alignment();
            if (spec.Horizontal is not null)
            {
                alignment.Horizontal = MapHorizontal(spec.Horizontal);
            }

            if (spec.Vertical is not null)
            {
                alignment.Vertical = MapVertical(spec.Vertical);
            }

            if (spec.WrapText is not null)
            {
                alignment.WrapText = spec.WrapText.Value;
            }

            xf.Alignment = alignment;
            xf.ApplyAlignment = true;
        }

        return DedupeXf(xf);
    }

    /// <summary>Creates a differential format (dxf) for a conditional cell_is rule; returns the dxf index.</summary>
    public uint AddConditionalDxf(bool? bold, string? fontColor, string? fillColor)
    {
        if (bold is null && fontColor is null && fillColor is null)
        {
            throw OfficeMcpException.InvalidData("для cell_is укажите хотя бы один из bold/fontColor/fillColor");
        }

        var dxf = new DifferentialFormat();
        if (bold is not null || fontColor is not null)
        {
            var font = new Font();
            if (bold is not null)
            {
                font.Bold = new Bold { Val = bold.Value };
            }

            if (fontColor is not null)
            {
                font.Color = new Color { Rgb = ExcelColor.ToArgb(fontColor) };
            }

            dxf.Append(font);
        }

        if (fillColor is not null)
        {
            // In a dxf the visible solid cell color is the pattern's bgColor (not fgColor).
            dxf.Append(new Fill(new PatternFill
            {
                BackgroundColor = new BackgroundColor { Rgb = ExcelColor.ToArgb(fillColor) },
            }));
        }

        var dxfs = EnsureDifferentialFormats();
        foreach (var existing in dxfs.Elements<DifferentialFormat>())
        {
            if (existing.OuterXml == dxf.OuterXml)
            {
                return (uint)dxfs.Elements<DifferentialFormat>().ToList().IndexOf(existing);
            }
        }

        dxfs.Append(dxf);
        dxfs.Count = (uint)dxfs.Elements<DifferentialFormat>().Count();
        return dxfs.Count.Value - 1;
    }

    public void Save() => styles.Save();

    private uint ResolveNumberFormat(string code)
    {
        if (BuiltInNumberFormats.TryGetValue(code, out var builtIn))
        {
            return builtIn;
        }

        var numFmts = EnsureNumberingFormats();
        uint nextId = 164;
        foreach (var existing in numFmts.Elements<NumberingFormat>())
        {
            if (string.Equals(existing.FormatCode?.Value, code, StringComparison.Ordinal))
            {
                return existing.NumberFormatId!.Value;
            }

            if (existing.NumberFormatId?.Value >= nextId)
            {
                nextId = existing.NumberFormatId.Value + 1;
            }
        }

        numFmts.Append(new NumberingFormat { NumberFormatId = nextId, FormatCode = code });
        numFmts.Count = (uint)numFmts.Elements<NumberingFormat>().Count();
        return nextId;
    }

    private static T SourceStyle<T>(T[] items, uint index, string field)
    {
        if (index >= items.Length)
        {
            throw OfficeMcpException.InvalidData(
                $"styles.xml: индекс {field}={index} вне диапазона; восстановите стили в Excel");
        }
        return items[index];
    }

    private CellFormat CloneXf(uint? currentXf) =>
        (CellFormat)SourceStyle(sourceFormats, currentXf ?? 0u, "cellXfs").CloneNode(true);

    private Font BuildFont(Font baseFont, CellFormatSpec spec)
    {
        var font = (Font)baseFont.CloneNode(true);
        if (spec.Bold is not null)
        {
            font.Bold = new Bold { Val = spec.Bold.Value };
        }

        if (spec.Italic is not null)
        {
            font.Italic = new Italic { Val = spec.Italic.Value };
        }

        if (spec.Underline is not null)
        {
            font.Underline = new Underline { Val = spec.Underline.Value ? UnderlineValues.Single : UnderlineValues.None };
        }

        if (spec.FontName is not null)
        {
            font.FontName = new FontName { Val = spec.FontName };
        }

        if (spec.FontSize is not null)
        {
            if (spec.FontSize is < 1 or > 409)
            {
                throw OfficeMcpException.InvalidData("fontSize должен быть в диапазоне 1..409");
            }

            font.FontSize = new FontSize { Val = spec.FontSize.Value };
        }

        if (spec.FontColor is not null)
        {
            font.Color = new Color { Rgb = ExcelColor.ToArgb(spec.FontColor) };
        }

        return font;
    }

    private static Border BuildBorder(Border baseBorder, string style, string? color)
    {
        var border = (Border)baseBorder.CloneNode(true);
        var styleValue = MapBorderStyle(style);
        var argb = ExcelColor.ToArgb(color ?? "#000000");

        border.LeftBorder = new LeftBorder { Style = styleValue, Color = new Color { Rgb = argb } };
        border.RightBorder = new RightBorder { Style = styleValue, Color = new Color { Rgb = argb } };
        border.TopBorder = new TopBorder { Style = styleValue, Color = new Color { Rgb = argb } };
        border.BottomBorder = new BottomBorder { Style = styleValue, Color = new Color { Rgb = argb } };
        return border;
    }

    private uint DedupeFont(Font candidate)
    {
        var fonts = styles.Fonts!;
        var list = fonts.Elements<Font>().ToList();
        for (var i = 0; i < list.Count; i++)
        {
            if (list[i].OuterXml == candidate.OuterXml)
            {
                return (uint)i;
            }
        }

        fonts.Append(candidate);
        fonts.Count = (uint)list.Count + 1;
        return fonts.Count.Value - 1;
    }

    private uint DedupeFill(Fill candidate)
    {
        var fills = styles.Fills!;
        var list = fills.Elements<Fill>().ToList();
        for (var i = 0; i < list.Count; i++)
        {
            if (list[i].OuterXml == candidate.OuterXml)
            {
                return (uint)i;
            }
        }

        fills.Append(candidate);
        fills.Count = (uint)list.Count + 1;
        return fills.Count.Value - 1;
    }

    private uint DedupeBorder(Border candidate)
    {
        var borders = styles.Borders!;
        var list = borders.Elements<Border>().ToList();
        for (var i = 0; i < list.Count; i++)
        {
            if (list[i].OuterXml == candidate.OuterXml)
            {
                return (uint)i;
            }
        }

        borders.Append(candidate);
        borders.Count = (uint)list.Count + 1;
        return borders.Count.Value - 1;
    }

    private uint DedupeXf(CellFormat candidate)
    {
        var formats = styles.CellFormats!;
        var list = formats.Elements<CellFormat>().ToList();
        for (var i = 0; i < list.Count; i++)
        {
            if (list[i].OuterXml == candidate.OuterXml)
            {
                return (uint)i;
            }
        }

        formats.Append(candidate);
        formats.Count = (uint)list.Count + 1;
        return formats.Count.Value - 1;
    }

    private NumberingFormats EnsureNumberingFormats()
    {
        if (styles.NumberingFormats is not null)
        {
            return styles.NumberingFormats;
        }

        var numFmts = new NumberingFormats();
        styles.InsertAt(numFmts, 0); // numFmts is the first element in the stylesheet schema
        return numFmts;
    }

    private DifferentialFormats EnsureDifferentialFormats()
    {
        if (styles.DifferentialFormats is not null)
        {
            return styles.DifferentialFormats;
        }

        var dxfs = new DifferentialFormats();
        OpenXmlElement? anchor = null;
        foreach (var child in styles.ChildElements)
        {
            if (child is TableStyles or Colors or ExtensionList)
            {
                anchor = child;
                break;
            }
        }

        if (anchor is null)
        {
            styles.Append(dxfs);
        }
        else
        {
            styles.InsertBefore(dxfs, anchor);
        }

        return dxfs;
    }

    private static readonly Dictionary<string, uint> BuiltInNumberFormats = new(StringComparer.Ordinal)
    {
        ["General"] = 0,
        ["0"] = 1,
        ["0.00"] = 2,
        ["#,##0"] = 3,
        ["#,##0.00"] = 4,
        ["0%"] = 9,
        ["0.00%"] = 10,
        ["0.00E+00"] = 11,
        ["# ?/?"] = 12,
        ["# ??/??"] = 13,
        ["mm-dd-yy"] = 14,
        ["d-mmm-yy"] = 15,
        ["d-mmm"] = 16,
        ["mmm-yy"] = 17,
        ["h:mm AM/PM"] = 18,
        ["h:mm:ss AM/PM"] = 19,
        ["h:mm"] = 20,
        ["h:mm:ss"] = 21,
        ["m/d/yy h:mm"] = 22,
        ["@"] = 49,
    };

    private static BorderStyleValues MapBorderStyle(string style) => style.ToLowerInvariant() switch
    {
        "none" => BorderStyleValues.None,
        "thin" => BorderStyleValues.Thin,
        "medium" => BorderStyleValues.Medium,
        "thick" => BorderStyleValues.Thick,
        "dashed" => BorderStyleValues.Dashed,
        "dotted" => BorderStyleValues.Dotted,
        "double" => BorderStyleValues.Double,
        "hair" => BorderStyleValues.Hair,
        _ => throw OfficeMcpException.InvalidData(
            $"borderStyle должен быть none/thin/medium/thick/dashed/dotted/double/hair, получено '{style}'"),
    };

    private static HorizontalAlignmentValues MapHorizontal(string value) => value.ToLowerInvariant() switch
    {
        "general" => HorizontalAlignmentValues.General,
        "left" => HorizontalAlignmentValues.Left,
        "center" => HorizontalAlignmentValues.Center,
        "right" => HorizontalAlignmentValues.Right,
        "justify" => HorizontalAlignmentValues.Justify,
        "fill" => HorizontalAlignmentValues.Fill,
        _ => throw OfficeMcpException.InvalidData(
            $"horizontal должен быть general/left/center/right/justify/fill, получено '{value}'"),
    };

    private static VerticalAlignmentValues MapVertical(string value) => value.ToLowerInvariant() switch
    {
        "top" => VerticalAlignmentValues.Top,
        "center" => VerticalAlignmentValues.Center,
        "bottom" => VerticalAlignmentValues.Bottom,
        "justify" => VerticalAlignmentValues.Justify,
        _ => throw OfficeMcpException.InvalidData(
            $"vertical должен быть top/center/bottom/justify, получено '{value}'"),
    };
}
