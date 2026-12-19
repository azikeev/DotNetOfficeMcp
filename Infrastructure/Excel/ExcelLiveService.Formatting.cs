using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelInterop = Microsoft.Office.Interop.Excel;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;
using ExcelFont = Microsoft.Office.Interop.Excel.Font;
using ExcelInterior = Microsoft.Office.Interop.Excel.Interior;
using ExcelBorders = Microsoft.Office.Interop.Excel.Borders;
using ExcelFormatConditions = Microsoft.Office.Interop.Excel.FormatConditions;
using ExcelFormatCondition = Microsoft.Office.Interop.Excel.FormatCondition;
using ExcelColorScale = Microsoft.Office.Interop.Excel.ColorScale;
using ExcelDatabar = Microsoft.Office.Interop.Excel.Databar;
using ExcelValidationRule = Microsoft.Office.Interop.Excel.Validation;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.4: formatting in live mode via COM. NumberFormat uses locale-independent US codes;
/// colors are OLE (r + g&lt;&lt;8 + b&lt;&lt;16). Conditional formats use FormatConditions.Add/AddColorScale/
/// AddDatabar; validation uses Validation.Delete then Add. Every acquired RCW is released.
/// </summary>
public sealed partial class ExcelLiveService
{
    public Task<string> SetNumberFormatAsync(string workbook, string sheet, string range, string format, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            if (string.IsNullOrWhiteSpace(format))
            {
                throw OfficeMcpException.InvalidData("код числового формата пуст");
            }

            var bounds = RangeRef.Parse(range);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                rng.NumberFormat = format;
                return bounds.Address;
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> SetFormatAsync(string workbook, string sheet, string range, CellFormatSpec spec, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var bounds = RangeRef.Parse(range);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelFont? font = null;
            ExcelInterior? interior = null;
            ExcelBorders? borders = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];

                var touchesFont = spec.Bold is not null || spec.Italic is not null || spec.Underline is not null
                    || spec.FontName is not null || spec.FontSize is not null || spec.FontColor is not null;
                if (touchesFont)
                {
                    font = rng.Font;
                    if (spec.Bold is not null)
                    {
                        font.Bold = spec.Bold.Value;
                    }

                    if (spec.Italic is not null)
                    {
                        font.Italic = spec.Italic.Value;
                    }

                    if (spec.Underline is not null)
                    {
                        font.Underline = spec.Underline.Value
                            ? ExcelInterop.XlUnderlineStyle.xlUnderlineStyleSingle
                            : ExcelInterop.XlUnderlineStyle.xlUnderlineStyleNone;
                    }

                    if (spec.FontName is not null)
                    {
                        font.Name = spec.FontName;
                    }

                    if (spec.FontSize is not null)
                    {
                        if (spec.FontSize is < 1 or > 409)
                        {
                            throw OfficeMcpException.InvalidData("fontSize должен быть в диапазоне 1..409");
                        }

                        font.Size = spec.FontSize.Value;
                    }

                    if (spec.FontColor is not null)
                    {
                        font.Color = ExcelColor.ToOle(spec.FontColor);
                    }
                }

                if (spec.FillColor is not null)
                {
                    interior = rng.Interior;
                    interior.Color = ExcelColor.ToOle(spec.FillColor);
                }

                if (spec.Horizontal is not null)
                {
                    rng.HorizontalAlignment = MapHAlign(spec.Horizontal);
                }

                if (spec.Vertical is not null)
                {
                    rng.VerticalAlignment = MapVAlign(spec.Vertical);
                }

                if (spec.WrapText is not null)
                {
                    rng.WrapText = spec.WrapText.Value;
                }

                if (spec.BorderStyle is not null)
                {
                    borders = rng.Borders;
                    var (lineStyle, weight) = MapBorder(spec.BorderStyle);
                    borders.LineStyle = lineStyle;
                    if (lineStyle != ExcelInterop.XlLineStyle.xlLineStyleNone)
                    {
                        borders.Weight = weight;
                        borders.Color = ExcelColor.ToOle(spec.BorderColor ?? "#000000");
                    }
                }

                return bounds.Address;
            }
            finally
            {
                ComRelease.Release(borders, interior, font, rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> SetConditionalFormatAsync(string workbook, string sheet, string range, ConditionalFormatSpec spec, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var bounds = RangeRef.Parse(range);
            var type = spec.Type?.ToLowerInvariant();
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelFormatConditions? fcs = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                fcs = rng.FormatConditions;

                if (type == "clear")
                {
                    fcs.Delete();
                    return bounds.Address;
                }

                switch (type)
                {
                    case "cell_is":
                    {
                        var op = MapXlCfOperator(spec.Operator);
                        if (string.IsNullOrWhiteSpace(spec.Formula1))
                        {
                            throw OfficeMcpException.InvalidData("для cell_is укажите formula1");
                        }

                        var needsSecond = op is ExcelInterop.XlFormatConditionOperator.xlBetween or ExcelInterop.XlFormatConditionOperator.xlNotBetween;
                        if (needsSecond && string.IsNullOrWhiteSpace(spec.Formula2))
                        {
                            throw OfficeMcpException.InvalidData("для between/not_between укажите formula2");
                        }

                        if (spec.Bold is null && spec.FontColor is null && spec.FillColor is null)
                        {
                            throw OfficeMcpException.InvalidData("для cell_is укажите хотя бы один из bold/fontColor/fillColor");
                        }

                        var fc = (ExcelFormatCondition)fcs.Add(ExcelInterop.XlFormatConditionType.xlCellValue, op,
                            spec.Formula1!, needsSecond ? spec.Formula2! : Type.Missing);
                        try
                        {
                            if (spec.Bold is not null || spec.FontColor is not null)
                            {
                                var cfFont = fc.Font;
                                try
                                {
                                    if (spec.Bold is not null)
                                    {
                                        cfFont.Bold = spec.Bold.Value;
                                    }

                                    if (spec.FontColor is not null)
                                    {
                                        cfFont.Color = ExcelColor.ToOle(spec.FontColor);
                                    }
                                }
                                finally
                                {
                                    ComRelease.Release(cfFont);
                                }
                            }

                            if (spec.FillColor is not null)
                            {
                                var cfInterior = fc.Interior;
                                try
                                {
                                    cfInterior.Color = ExcelColor.ToOle(spec.FillColor);
                                }
                                finally
                                {
                                    ComRelease.Release(cfInterior);
                                }
                            }
                        }
                        finally
                        {
                            ComRelease.Release(fc);
                        }

                        break;
                    }

                    case "color_scale":
                    {
                        var colors = spec.Colors;
                        if (colors is null || (colors.Length != 2 && colors.Length != 3))
                        {
                            throw OfficeMcpException.InvalidData("для color_scale укажите colors из 2 или 3 цветов '#RRGGBB'");
                        }

                        var scale = (ExcelColorScale)fcs.AddColorScale(colors.Length);
                        try
                        {
                            for (var i = 0; i < colors.Length; i++)
                            {
                                var criterion = scale.ColorScaleCriteria[i + 1];
                                try
                                {
                                    var formatColor = criterion.FormatColor;
                                    try
                                    {
                                        formatColor.Color = ExcelColor.ToOle(colors[i]);
                                    }
                                    finally
                                    {
                                        ComRelease.Release(formatColor);
                                    }
                                }
                                finally
                                {
                                    ComRelease.Release(criterion);
                                }
                            }
                        }
                        finally
                        {
                            ComRelease.Release(scale);
                        }

                        break;
                    }

                    case "data_bar":
                    {
                        var bar = (ExcelDatabar)fcs.AddDatabar();
                        try
                        {
                            var barColor = (ExcelInterop.FormatColor)bar.BarColor;
                            try
                            {
                                barColor.Color = ExcelColor.ToOle(spec.Color ?? "#638EC6");
                            }
                            finally
                            {
                                ComRelease.Release(barColor);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(bar);
                        }

                        break;
                    }

                    default:
                        throw OfficeMcpException.InvalidData(
                            $"type должен быть 'cell_is', 'color_scale', 'data_bar' или 'clear', получено '{spec.Type}'");
                }

                return bounds.Address;
            }
            finally
            {
                ComRelease.Release(fcs, rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> SetDataValidationAsync(string workbook, string sheet, string range, DataValidationSpec spec, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var bounds = RangeRef.Parse(range);
            var type = spec.Type?.ToLowerInvariant();
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelValidationRule? validation = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                validation = rng.Validation;

                if (type == "clear")
                {
                    validation.Delete();
                    return bounds.Address;
                }

                var validationType = MapXlValidationType(type);
                validation.Delete(); // replace any existing validation on the range

                if (validationType is ExcelInterop.XlDVType.xlValidateList or ExcelInterop.XlDVType.xlValidateCustom)
                {
                    if (string.IsNullOrWhiteSpace(spec.Formula1))
                    {
                        throw OfficeMcpException.InvalidData($"для {type} укажите formula1");
                    }

                    validation.Add(validationType, ExcelInterop.XlDVAlertStyle.xlValidAlertStop,
                        ExcelInterop.XlFormatConditionOperator.xlBetween, spec.Formula1!);
                }
                else
                {
                    var op = MapXlValidationOperator(spec.Operator);
                    if (string.IsNullOrWhiteSpace(spec.Formula1))
                    {
                        throw OfficeMcpException.InvalidData($"для {type} укажите formula1");
                    }

                    var needsSecond = op is ExcelInterop.XlFormatConditionOperator.xlBetween or ExcelInterop.XlFormatConditionOperator.xlNotBetween;
                    if (needsSecond && string.IsNullOrWhiteSpace(spec.Formula2))
                    {
                        throw OfficeMcpException.InvalidData("для between/not_between укажите formula2");
                    }

                    validation.Add(validationType, ExcelInterop.XlDVAlertStyle.xlValidAlertStop, op,
                        spec.Formula1!, needsSecond ? spec.Formula2! : Type.Missing);
                }

                validation.IgnoreBlank = spec.AllowBlank;
                validation.InCellDropdown = spec.ShowDropdown;
                if (spec.ErrorMessage is not null)
                {
                    validation.ShowError = true;
                    validation.ErrorMessage = spec.ErrorMessage;
                    if (spec.ErrorTitle is not null)
                    {
                        validation.ErrorTitle = spec.ErrorTitle;
                    }
                }

                if (spec.InputMessage is not null)
                {
                    validation.ShowInput = true;
                    validation.InputMessage = spec.InputMessage;
                    if (spec.InputTitle is not null)
                    {
                        validation.InputTitle = spec.InputTitle;
                    }
                }

                return bounds.Address;
            }
            finally
            {
                ComRelease.Release(validation, rng, ws, wb);
            }
        }, cancellationToken);

    private static ExcelInterop.XlHAlign MapHAlign(string value) => value.ToLowerInvariant() switch
    {
        "general" => ExcelInterop.XlHAlign.xlHAlignGeneral,
        "left" => ExcelInterop.XlHAlign.xlHAlignLeft,
        "center" => ExcelInterop.XlHAlign.xlHAlignCenter,
        "right" => ExcelInterop.XlHAlign.xlHAlignRight,
        "justify" => ExcelInterop.XlHAlign.xlHAlignJustify,
        "fill" => ExcelInterop.XlHAlign.xlHAlignFill,
        _ => throw OfficeMcpException.InvalidData(
            $"horizontal должен быть general/left/center/right/justify/fill, получено '{value}'"),
    };

    private static ExcelInterop.XlVAlign MapVAlign(string value) => value.ToLowerInvariant() switch
    {
        "top" => ExcelInterop.XlVAlign.xlVAlignTop,
        "center" => ExcelInterop.XlVAlign.xlVAlignCenter,
        "bottom" => ExcelInterop.XlVAlign.xlVAlignBottom,
        "justify" => ExcelInterop.XlVAlign.xlVAlignJustify,
        _ => throw OfficeMcpException.InvalidData(
            $"vertical должен быть top/center/bottom/justify, получено '{value}'"),
    };

    private static (ExcelInterop.XlLineStyle Style, ExcelInterop.XlBorderWeight Weight) MapBorder(string style) => style.ToLowerInvariant() switch
    {
        "none" => (ExcelInterop.XlLineStyle.xlLineStyleNone, ExcelInterop.XlBorderWeight.xlThin),
        "thin" => (ExcelInterop.XlLineStyle.xlContinuous, ExcelInterop.XlBorderWeight.xlThin),
        "medium" => (ExcelInterop.XlLineStyle.xlContinuous, ExcelInterop.XlBorderWeight.xlMedium),
        "thick" => (ExcelInterop.XlLineStyle.xlContinuous, ExcelInterop.XlBorderWeight.xlThick),
        "hair" => (ExcelInterop.XlLineStyle.xlContinuous, ExcelInterop.XlBorderWeight.xlHairline),
        "dashed" => (ExcelInterop.XlLineStyle.xlDash, ExcelInterop.XlBorderWeight.xlThin),
        "dotted" => (ExcelInterop.XlLineStyle.xlDot, ExcelInterop.XlBorderWeight.xlThin),
        "double" => (ExcelInterop.XlLineStyle.xlDouble, ExcelInterop.XlBorderWeight.xlThick),
        _ => throw OfficeMcpException.InvalidData(
            $"borderStyle должен быть none/thin/medium/thick/dashed/dotted/double/hair, получено '{style}'"),
    };

    private static ExcelInterop.XlFormatConditionOperator MapXlCfOperator(string? op) => op?.ToLowerInvariant() switch
    {
        "greater" => ExcelInterop.XlFormatConditionOperator.xlGreater,
        "less" => ExcelInterop.XlFormatConditionOperator.xlLess,
        "equal" => ExcelInterop.XlFormatConditionOperator.xlEqual,
        "not_equal" => ExcelInterop.XlFormatConditionOperator.xlNotEqual,
        "greater_or_equal" => ExcelInterop.XlFormatConditionOperator.xlGreaterEqual,
        "less_or_equal" => ExcelInterop.XlFormatConditionOperator.xlLessEqual,
        "between" => ExcelInterop.XlFormatConditionOperator.xlBetween,
        "not_between" => ExcelInterop.XlFormatConditionOperator.xlNotBetween,
        _ => throw OfficeMcpException.InvalidData(
            $"op должен быть greater/less/equal/not_equal/greater_or_equal/less_or_equal/between/not_between, получено '{op}'"),
    };

    private static ExcelInterop.XlDVType MapXlValidationType(string? type) => type?.ToLowerInvariant() switch
    {
        "list" => ExcelInterop.XlDVType.xlValidateList,
        "whole" => ExcelInterop.XlDVType.xlValidateWholeNumber,
        "decimal" => ExcelInterop.XlDVType.xlValidateDecimal,
        "text_length" => ExcelInterop.XlDVType.xlValidateTextLength,
        "date" => ExcelInterop.XlDVType.xlValidateDate,
        "time" => ExcelInterop.XlDVType.xlValidateTime,
        "custom" => ExcelInterop.XlDVType.xlValidateCustom,
        _ => throw OfficeMcpException.InvalidData(
            $"type должен быть list/whole/decimal/text_length/date/time/custom/clear, получено '{type}'"),
    };

    private static ExcelInterop.XlFormatConditionOperator MapXlValidationOperator(string? op) => op?.ToLowerInvariant() switch
    {
        null or "" or "between" => ExcelInterop.XlFormatConditionOperator.xlBetween,
        "not_between" => ExcelInterop.XlFormatConditionOperator.xlNotBetween,
        "equal" => ExcelInterop.XlFormatConditionOperator.xlEqual,
        "not_equal" => ExcelInterop.XlFormatConditionOperator.xlNotEqual,
        "greater" => ExcelInterop.XlFormatConditionOperator.xlGreater,
        "less" => ExcelInterop.XlFormatConditionOperator.xlLess,
        "greater_or_equal" => ExcelInterop.XlFormatConditionOperator.xlGreaterEqual,
        "less_or_equal" => ExcelInterop.XlFormatConditionOperator.xlLessEqual,
        _ => throw OfficeMcpException.InvalidData(
            $"op должен быть between/not_between/equal/not_equal/greater/less/greater_or_equal/less_or_equal, получено '{op}'"),
    };
}
