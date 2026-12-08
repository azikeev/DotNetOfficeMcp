using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>File-mode workbook metadata tools (stage 3.6): core/app/custom properties.</summary>
public sealed partial class ExcelFileTools
{
    [McpServerTool(Name = "excel_file_get_properties", ReadOnly = true, Idempotent = true)]
    [Description("Read workbook metadata from an .xlsx file on disk: title, subject, author, keywords, " +
                 "description, category, company, manager, lastModifiedBy, created/modified (read-only " +
                 "ISO 8601 UTC) and custom properties. Custom values are string/number/boolean; date-valued " +
                 "custom properties are returned as ISO 8601 strings. Absent properties are null.")]
    public WorkbookProperties GetProperties(
        [Description("Path of the .xlsx file")] string path) =>
        workbooks.GetProperties(path);

    [McpServerTool(Name = "excel_file_set_properties", Destructive = true, Idempotent = true)]
    [Description("Update workbook metadata in an .xlsx file on disk. Only provided fields change; an empty " +
                 "string clears a built-in property. 'custom' is a map of name to string/number/boolean " +
                 "(null deletes the property). Creation/modification dates are managed by Excel and cannot " +
                 "be set. Returns the resulting properties.")]
    public WorkbookProperties SetProperties(
        [Description("Path of the .xlsx file")] string path,
        [Description("Document title")] string? title = null,
        [Description("Document subject")] string? subject = null,
        [Description("Author name")] string? author = null,
        [Description("Keywords")] string? keywords = null,
        [Description("Description / comments")] string? description = null,
        [Description("Category")] string? category = null,
        [Description("Company name")] string? company = null,
        [Description("Manager name")] string? manager = null,
        [Description("Custom properties: name -> string/number/boolean; null deletes")] Dictionary<string, JsonElement>? custom = null) =>
        workbooks.SetProperties(path, new PropertiesSpec(title, subject, author, keywords, description,
            category, company, manager, custom));
}
