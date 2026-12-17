using OfficeDotNetMCP.Infrastructure.Io;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.4: formatting in file mode. set_number_format/set_format materialize cells (capped at
/// MaxFormatCells) and edit the stylesheet via StylesheetEditor; set_conditional_format/set_data_validation
/// write sqref-based rules without materializing cells. The XML showDropDown attribute is inverted
/// relative to COM InCellDropdown (true hides the dropdown).
/// </summary>
public sealed partial class OpenXmlWorkbookService
{
    private const int MaxFormatCells = 100_000;

    public string SetNumberFormat(string path, string sheet, string range, string format)
    {
        var bounds = RangeRef.Parse(range);
        ValidateFormatBounds(bounds);
        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var part = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            var sheetData = EnsureSheetData(part);
            var editor = new StylesheetEditor(doc.WorkbookPart!);
            ForEachCell(sheetData, bounds, cell => cell.StyleIndex = editor.ApplyNumberFormat(cell.StyleIndex?.Value, format));
            editor.Save();
            part.Worksheet!.Save();
            return bounds.Address;
        });
    }

    public string SetFormat(string path, string sheet, string range, CellFormatSpec spec)
    {
        var bounds = RangeRef.Parse(range);
        ValidateFormatBounds(bounds);
        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var part = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            var sheetData = EnsureSheetData(part);
            var editor = new StylesheetEditor(doc.WorkbookPart!);
            ForEachCell(sheetData, bounds, cell => cell.StyleIndex = editor.ApplyFormat(cell.StyleIndex?.Value, spec));
            editor.Save();
            part.Worksheet!.Save();
            return bounds.Address;
        });
    }

    public string SetConditionalFormat(string path, string sheet, string range, ConditionalFormatSpec spec)
    {
        var bounds = RangeRef.Parse(range);
        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var part = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            var worksheet = part.Worksheet!;
            var type = spec.Type?.ToLowerInvariant();

            if (type == "clear")
            {
                RemoveConditionalFormatting(worksheet, bounds);
                worksheet.Save();
                return bounds.Address;
            }

            var editor = new StylesheetEditor(doc.WorkbookPart!);
            var rule = BuildCfRule(spec, type, editor, NextCfPriority(worksheet));
            var cf = new ConditionalFormatting
            {
                SequenceOfReferences = new ListValue<StringValue> { InnerText = bounds.Address },
            };
            cf.Append(rule);
            InsertConditionalFormatting(worksheet, cf);
            editor.Save();
            worksheet.Save();
            return bounds.Address;
        });
    }

    public string SetDataValidation(string path, string sheet, string range, DataValidationSpec spec)
    {
        var bounds = RangeRef.Parse(range);
        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var part = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            var worksheet = part.Worksheet!;
            var type = spec.Type?.ToLowerInvariant();

            if (type == "clear")
            {
                RemoveDataValidations(worksheet, bounds);
                worksheet.Save();
                return bounds.Address;
            }

            var validation = BuildDataValidation(spec, type, bounds);
            var validations = EnsureDataValidations(worksheet);
            RemoveOverlappingValidations(validations, bounds);
            validations.Append(validation);
            validations.Count = (uint)validations.Elements<DataValidation>().Count();
            worksheet.Save();
            return bounds.Address;
        });
    }

    private static void ValidateFormatBounds(RangeRef bounds)
    {
        long cells = (long)bounds.RowCount * bounds.ColumnCount;
        if (cells > MaxFormatCells)
        {
            throw OfficeMcpException.InvalidData(
                $"диапазон слишком велик для файлового режима ({cells} ячеек, лимит {MaxFormatCells}); используйте live-режим для целых столбцов");
        }
    }

    private static SheetData EnsureSheetData(WorksheetPart part)
    {
        var sheetData = part.Worksheet!.GetFirstChild<SheetData>();
        if (sheetData is null)
        {
            sheetData = part.Worksheet.AppendChild(new SheetData());
        }

        return sheetData;
    }

    private static void ForEachCell(SheetData sheetData, RangeRef bounds, Action<Cell> action)
    {
        for (var r = bounds.Start.Row; r <= bounds.End.Row; r++)
        {
            var row = EnsureRow(sheetData, (uint)r);
            for (var c = bounds.Start.Column; c <= bounds.End.Column; c++)
            {
                var reference = new CellRef(r, c);
                var cell = row.Elements<Cell>().FirstOrDefault(x =>
                    string.Equals(x.CellReference, reference.Address, StringComparison.OrdinalIgnoreCase));
                if (cell is null)
                {
                    cell = new Cell { CellReference = reference.Address };
                    InsertCellInOrder(row, cell, reference.Column);
                }

                action(cell);
            }
        }
    }

    private static Row EnsureRow(SheetData sheetData, uint rowIndex)
    {
        var row = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value == rowIndex);
        if (row is not null)
        {
            return row;
        }

        row = new Row { RowIndex = rowIndex };
        var nextRow = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value > rowIndex);
        if (nextRow is null)
        {
            sheetData.Append(row);
        }
        else
        {
            sheetData.InsertBefore(row, nextRow);
        }

        return row;
    }

    private static void InsertCellInOrder(Row row, Cell cell, int column)
    {
        var nextCell = row.Elements<Cell>().FirstOrDefault(x => x.CellReference is not null
            && CellRef.Parse(x.CellReference.Value!).Column > column);
        if (nextCell is null)
        {
            row.Append(cell);
        }
        else
        {
            row.InsertBefore(cell, nextCell);
        }
    }

    private ConditionalFormattingRule BuildCfRule(ConditionalFormatSpec spec, string? type, StylesheetEditor editor, int priority)
    {
        switch (type)
        {
            case "cell_is":
            {
                var op = MapCfOperator(spec.Operator);
                if (string.IsNullOrWhiteSpace(spec.Formula1))
                {
                    throw OfficeMcpException.InvalidData("для cell_is укажите formula1");
                }

                var opToken = spec.Operator?.ToLowerInvariant();
                var needsSecond = opToken is "between" or "not_between";
                if (needsSecond && string.IsNullOrWhiteSpace(spec.Formula2))
                {
                    throw OfficeMcpException.InvalidData("для between/not_between укажите formula2");
                }

                var rule = new ConditionalFormattingRule
                {
                    Type = ConditionalFormatValues.CellIs,
                    Operator = op,
                    FormatId = editor.AddConditionalDxf(spec.Bold, spec.FontColor, spec.FillColor),
                    Priority = priority,
                };
                rule.Append(new Formula(StripEquals(spec.Formula1!)));
                if (needsSecond)
                {
                    rule.Append(new Formula(StripEquals(spec.Formula2!)));
                }

                return rule;
            }

            case "color_scale":
            {
                var colors = spec.Colors;
                if (colors is null || (colors.Length != 2 && colors.Length != 3))
                {
                    throw OfficeMcpException.InvalidData("для color_scale укажите colors из 2 или 3 цветов '#RRGGBB'");
                }

                var scale = new ColorScale();
                scale.Append(new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min });
                if (colors.Length == 3)
                {
                    scale.Append(new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Percentile, Val = "50" });
                }

                scale.Append(new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max });
                foreach (var color in colors)
                {
                    scale.Append(new Color { Rgb = ExcelColor.ToArgb(color) });
                }

                var scaleRule = new ConditionalFormattingRule
                {
                    Type = ConditionalFormatValues.ColorScale,
                    Priority = priority,
                };
                scaleRule.Append(scale);
                return scaleRule;
            }

            case "data_bar":
            {
                var bar = new DataBar(
                    new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min },
                    new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max },
                    new Color { Rgb = ExcelColor.ToArgb(spec.Color ?? "#638EC6") });
                var barRule = new ConditionalFormattingRule
                {
                    Type = ConditionalFormatValues.DataBar,
                    Priority = priority,
                };
                barRule.Append(bar);
                return barRule;
            }

            default:
                throw OfficeMcpException.InvalidData(
                    $"type должен быть 'cell_is', 'color_scale', 'data_bar' или 'clear', получено '{spec.Type}'");
        }
    }

    private static int NextCfPriority(Worksheet worksheet)
    {
        var max = 0;
        foreach (var rule in worksheet.Descendants<ConditionalFormattingRule>())
        {
            if (rule.Priority?.Value > max)
            {
                max = rule.Priority.Value;
            }
        }

        return max + 1;
    }

    private static void InsertConditionalFormatting(Worksheet worksheet, ConditionalFormatting cf)
    {
        var anchor = FirstChildAfter(worksheet, typeof(DataValidations), typeof(Hyperlinks), typeof(PrintOptions),
            typeof(PageMargins), typeof(PageSetup), typeof(HeaderFooter), typeof(RowBreaks), typeof(ColumnBreaks),
            typeof(CustomProperties), typeof(CellWatches), typeof(IgnoredErrors), typeof(Drawing),
            typeof(LegacyDrawing), typeof(LegacyDrawingHeaderFooter), typeof(Picture), typeof(OleObjects), typeof(Controls),
            typeof(WebPublishItems), typeof(TableParts), typeof(ExtensionList));
        if (anchor is null)
        {
            worksheet.Append(cf);
        }
        else
        {
            worksheet.InsertBefore(cf, anchor);
        }
    }

    private static void RemoveConditionalFormatting(Worksheet worksheet, RangeRef bounds)
    {
        foreach (var cf in worksheet.Elements<ConditionalFormatting>().ToList())
        {
            if (SqrefIntersects(cf.SequenceOfReferences?.InnerText, bounds))
            {
                cf.Remove();
            }
        }
    }

    private DataValidation BuildDataValidation(DataValidationSpec spec, string? type, RangeRef bounds)
    {
        var validationType = MapValidationType(type);
        var validation = new DataValidation
        {
            Type = validationType,
            AllowBlank = spec.AllowBlank,
            // XML showDropDown is inverted: true SUPPRESSES the in-cell dropdown.
            ShowDropDown = !spec.ShowDropdown,
            ShowInputMessage = spec.InputMessage is not null,
            ShowErrorMessage = spec.ErrorMessage is not null,
            SequenceOfReferences = new ListValue<StringValue> { InnerText = bounds.Address },
        };

        if (spec.ErrorTitle is not null)
        {
            validation.ErrorTitle = spec.ErrorTitle;
        }

        if (spec.ErrorMessage is not null)
        {
            validation.Error = spec.ErrorMessage;
        }

        if (spec.InputTitle is not null)
        {
            validation.PromptTitle = spec.InputTitle;
        }

        if (spec.InputMessage is not null)
        {
            validation.Prompt = spec.InputMessage;
        }

        if (type is not ("list" or "custom"))
        {
            var op = MapValidationOperator(spec.Operator);
            validation.Operator = op;
            if (string.IsNullOrWhiteSpace(spec.Formula1))
            {
                throw OfficeMcpException.InvalidData($"для {type} укажите formula1");
            }

            validation.Append(new Formula1(StripEquals(spec.Formula1!)));
            var opToken = spec.Operator?.ToLowerInvariant();
            var needsSecond = opToken is null or "" or "between" or "not_between";
            if (needsSecond)
            {
                if (string.IsNullOrWhiteSpace(spec.Formula2))
                {
                    throw OfficeMcpException.InvalidData("для between/not_between укажите formula2");
                }

                validation.Append(new Formula2(StripEquals(spec.Formula2!)));
            }
        }
        else
        {
            if (string.IsNullOrWhiteSpace(spec.Formula1))
            {
                throw OfficeMcpException.InvalidData($"для {type} укажите formula1");
            }

            var formula = StripEquals(spec.Formula1!);
            if (validationType == DataValidationValues.List && !LooksLikeReference(formula))
            {
                formula = "\"" + formula + "\""; // inline list items are stored quoted in XML
            }

            validation.Append(new Formula1(formula));
        }

        return validation;
    }

    private static DataValidations EnsureDataValidations(Worksheet worksheet)
    {
        var existing = worksheet.GetFirstChild<DataValidations>();
        if (existing is not null)
        {
            return existing;
        }

        var validations = new DataValidations();
        var anchor = FirstChildAfter(worksheet, typeof(Hyperlinks), typeof(PrintOptions), typeof(PageMargins),
            typeof(PageSetup), typeof(HeaderFooter), typeof(RowBreaks), typeof(ColumnBreaks), typeof(CustomProperties),
            typeof(CellWatches), typeof(IgnoredErrors), typeof(Drawing), typeof(LegacyDrawing),
            typeof(LegacyDrawingHeaderFooter), typeof(Picture), typeof(OleObjects), typeof(Controls),
            typeof(WebPublishItems), typeof(TableParts), typeof(ExtensionList));
        if (anchor is null)
        {
            worksheet.Append(validations);
        }
        else
        {
            worksheet.InsertBefore(validations, anchor);
        }

        return validations;
    }

    private static void RemoveOverlappingValidations(DataValidations validations, RangeRef bounds)
    {
        foreach (var dv in validations.Elements<DataValidation>().ToList())
        {
            if (SqrefIntersects(dv.SequenceOfReferences?.InnerText, bounds))
            {
                dv.Remove();
            }
        }
    }

    private static void RemoveDataValidations(Worksheet worksheet, RangeRef bounds)
    {
        var validations = worksheet.GetFirstChild<DataValidations>();
        if (validations is null)
        {
            return;
        }

        RemoveOverlappingValidations(validations, bounds);
        if (!validations.Elements<DataValidation>().Any())
        {
            validations.Remove();
        }
        else
        {
            validations.Count = (uint)validations.Elements<DataValidation>().Count();
        }
    }

    private static OpenXmlElement? FirstChildAfter(OpenXmlElement parent, params Type[] types)
    {
        foreach (var child in parent.ChildElements)
        {
            if (types.Contains(child.GetType()))
            {
                return child;
            }
        }

        return null;
    }

    private static bool SqrefIntersects(string? sqref, RangeRef bounds)
    {
        if (string.IsNullOrWhiteSpace(sqref))
        {
            return false;
        }

        foreach (var token in sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            RangeRef other;
            try
            {
                other = RangeRef.Parse(token);
            }
            catch (OfficeMcpException)
            {
                continue;
            }

            if (other.Start.Row <= bounds.End.Row && bounds.Start.Row <= other.End.Row &&
                other.Start.Column <= bounds.End.Column && bounds.Start.Column <= other.End.Column)
            {
                return true;
            }
        }

        return false;
    }

    private static string StripEquals(string formula) => formula.StartsWith('=') ? formula[1..] : formula;

    private static readonly Regex ReferencePattern = new(@"^[A-Za-z]{1,3}[0-9]+(:[A-Za-z]{1,3}[0-9]+)?$", RegexOptions.Compiled);

    private static bool LooksLikeReference(string formula) =>
        formula.Contains('!') || ReferencePattern.IsMatch(formula.Replace("$", ""));

    private static ConditionalFormattingOperatorValues MapCfOperator(string? op) => op?.ToLowerInvariant() switch
    {
        "greater" => ConditionalFormattingOperatorValues.GreaterThan,
        "less" => ConditionalFormattingOperatorValues.LessThan,
        "equal" => ConditionalFormattingOperatorValues.Equal,
        "not_equal" => ConditionalFormattingOperatorValues.NotEqual,
        "greater_or_equal" => ConditionalFormattingOperatorValues.GreaterThanOrEqual,
        "less_or_equal" => ConditionalFormattingOperatorValues.LessThanOrEqual,
        "between" => ConditionalFormattingOperatorValues.Between,
        "not_between" => ConditionalFormattingOperatorValues.NotBetween,
        _ => throw OfficeMcpException.InvalidData(
            $"op должен быть greater/less/equal/not_equal/greater_or_equal/less_or_equal/between/not_between, получено '{op}'"),
    };

    private static DataValidationValues MapValidationType(string? type) => type?.ToLowerInvariant() switch
    {
        "list" => DataValidationValues.List,
        "whole" => DataValidationValues.Whole,
        "decimal" => DataValidationValues.Decimal,
        "text_length" => DataValidationValues.TextLength,
        "date" => DataValidationValues.Date,
        "time" => DataValidationValues.Time,
        "custom" => DataValidationValues.Custom,
        _ => throw OfficeMcpException.InvalidData(
            $"type должен быть list/whole/decimal/text_length/date/time/custom/clear, получено '{type}'"),
    };

    private static DataValidationOperatorValues MapValidationOperator(string? op) => op?.ToLowerInvariant() switch
    {
        null or "" or "between" => DataValidationOperatorValues.Between,
        "not_between" => DataValidationOperatorValues.NotBetween,
        "equal" => DataValidationOperatorValues.Equal,
        "not_equal" => DataValidationOperatorValues.NotEqual,
        "greater" => DataValidationOperatorValues.GreaterThan,
        "less" => DataValidationOperatorValues.LessThan,
        "greater_or_equal" => DataValidationOperatorValues.GreaterThanOrEqual,
        "less_or_equal" => DataValidationOperatorValues.LessThanOrEqual,
        _ => throw OfficeMcpException.InvalidData(
            $"op должен быть between/not_between/equal/not_equal/greater/less/greater_or_equal/less_or_equal, получено '{op}'"),
    };
}