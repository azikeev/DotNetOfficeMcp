using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>Live-mode workbook metadata tools (stage 3.6): BuiltinDocumentProperties/CustomDocumentProperties.</summary>
public sealed partial class ExcelLiveTools
{
    [McpServerTool(Name = "excel_live_get_properties", ReadOnly = true, Idempotent = true)]
    [Description("Read metadata of a workbook open in Excel: title, subject, author, keywords, description, " +
                 "category, company, manager, lastModifiedBy, created/modified (read-only ISO 8601 UTC) and " +
                 "custom properties. Custom values are string/number/boolean; date-valued custom properties " +
                 "are returned as ISO 8601 strings. Unset properties are null.")]
    public Task<WorkbookProperties> GetProperties(
        [Description("Open workbook name (e.g. 'Book1.xlsx') or full path")] string workbook,
        CancellationToken cancellationToken = default) =>
        live.GetPropertiesAsync(workbook, cancellationToken);

    [McpServerTool(Name = "excel_live_set_properties", Destructive = true, Idempotent = true)]
    [Description("Update metadata of a workbook open in Excel. Only provided fields change; an empty string " +
                 "clears a built-in property. 'custom' is a map of name to string/number/boolean (null deletes " +
                 "the property). Creation/modification dates are managed by Excel on save and cannot be set. " +
                 "Note: Excel's 'remove personal information on save' setting may discard these values. " +
                 "Returns the resulting properties.")]
    public Task<WorkbookProperties> SetProperties(
        [Description("Open workbook name (e.g. 'Book1.xlsx') or full path")] string workbook,
        [Description("Document title")] string? title = null,
        [Description("Document subject")] string? subject = null,
        [Description("Author name")] string? author = null,
        [Description("Keywords")] string? keywords = null,
        [Description("Description / comments")] string? description = null,
        [Description("Category")] string? category = null,
        [Description("Company name")] string? company = null,
        [Description("Manager name")] string? manager = null,
        [Description("Custom properties: name -> string/number/boolean; null deletes")] Dictionary<string, JsonElement>? custom = null,
        CancellationToken cancellationToken = default) =>
        live.SetPropertiesAsync(workbook, new PropertiesSpec(title, subject, author, keywords, description,
            category, company, manager, custom), cancellationToken);
}
