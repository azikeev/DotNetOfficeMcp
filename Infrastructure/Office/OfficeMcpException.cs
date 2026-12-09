using ModelContextProtocol;

namespace OfficeDotNetMCP.Infrastructure.Office;

public enum OfficeErrorCode
{
    ExcelNotInstalled,
    ExcelLaunchFailed,
    ExcelNotRunning,
    WorkbookNotOpen,
    FileLockedByExcel,
    FileNotFound,
    InvalidPath,
    PathNotAllowed,
    ComCallFailed,
    InvalidRange,
    InvalidData,
    InvalidSheetName,
    SheetNotFound,
    FileAlreadyExists,
    WorkbookNeverSaved,
    InvalidName,
    NameNotFound,
    WordNotInstalled,
    WordLaunchFailed,
    WordNotRunning,
    DocumentNotOpen,
    FileLockedByWord,
    DocumentNeverSaved,
}

/// <summary>
/// Unified agent-facing error: a stable code, a human-readable message and an optional
/// hint telling the agent which tool/mode to use instead. Derives from McpException so
/// the MCP SDK propagates the message (with hint) to the client instead of a generic text.
/// </summary>
public sealed class OfficeMcpException : McpException
{
    public OfficeErrorCode Code { get; }
    public string? Hint { get; }

    public OfficeMcpException(OfficeErrorCode code, string message, string? hint = null, Exception? innerException = null)
        : base(message, innerException)
    {
        Code = code;
        Hint = hint;
    }

    public override string Message => Hint is null ? base.Message : $"{base.Message} {Hint}";

    public static OfficeMcpException ExcelNotInstalled() => new(
        OfficeErrorCode.ExcelNotInstalled,
        "Excel не установлен на этом компьютере: живые операции (excel_live_*) недоступны.",
        "Используйте файловые инструменты excel_file_* — они работают без установленного Office.");

    public static OfficeMcpException ExcelLaunchFailed(Exception inner) => new(
        OfficeErrorCode.ExcelLaunchFailed,
        "Не удалось запустить Excel через COM.",
        "Проверьте установку Office; для работы без Excel используйте excel_file_*.",
        inner);

    public static OfficeMcpException ExcelNotRunning() => new(
        OfficeErrorCode.ExcelNotRunning,
        "Excel не запущен: нет открытых книг.",
        "Откройте книгу через excel_live_open_workbook или используйте excel_file_*.");

    public static OfficeMcpException WorkbookNotOpen(string workbook) => new(
        OfficeErrorCode.WorkbookNotOpen,
        $"Книга '{workbook}' не открыта в Excel.",
        "Откройте её через excel_live_open_workbook или используйте excel_file_* для файла на диске.");

    public static OfficeMcpException FileLockedByExcel(string path) => new(
        OfficeErrorCode.FileLockedByExcel,
        $"Файл '{path}' заблокирован другим процессом (вероятно, открыт в Excel).",
        "Используйте живые инструменты excel_live_* для работы с открытой книгой.");

    public static OfficeMcpException FileNotFound(string path) => new(
        OfficeErrorCode.FileNotFound,
        $"Файл '{path}' не найден.",
        "Проверьте путь или создайте книгу через excel_file_create_workbook.");

    public static OfficeMcpException InvalidPath(string path, string reason) => new(
        OfficeErrorCode.InvalidPath,
        $"Некорректный путь '{path}': {reason}.");

    public static OfficeMcpException PathNotAllowed(string path) => new(
        OfficeErrorCode.PathNotAllowed,
        $"Путь '{path}' находится вне разрешённых каталогов.",
        "Разрешённые каталоги задаются переменной окружения OFFICEMCP_ALLOWED_DIRS.");

    public static OfficeMcpException InvalidRange(string range, string reason) => new(
        OfficeErrorCode.InvalidRange,
        $"Некорректный диапазон '{range}': {reason}.",
        "Используйте A1-нотацию: 'A1', 'B2:D10'.");

    public static OfficeMcpException InvalidData(string reason) => new(
        OfficeErrorCode.InvalidData,
        $"Некорректные данные: {reason}.");

    public static OfficeMcpException InvalidSheetName(string name, string reason) => new(
        OfficeErrorCode.InvalidSheetName,
        $"Некорректное имя листа '{name}': {reason}.",
        "Имя: 1–31 символ, без [ ] : * ? / \\, не начинается и не заканчивается апострофом.");

    public static OfficeMcpException SheetNotFound(string sheet, string workbook) => new(
        OfficeErrorCode.SheetNotFound,
        $"Лист '{sheet}' не найден в '{workbook}'.",
        "Получите список листов через excel_file_list_sheets или excel_live_list_workbooks.");

    public static OfficeMcpException FileAlreadyExists(string path) => new(
        OfficeErrorCode.FileAlreadyExists,
        $"Файл '{path}' уже существует.",
        "Выберите другой путь или работайте с существующим файлом через excel_file_read_range / excel_live_open_workbook.");

    public static OfficeMcpException WorkbookNeverSaved(string workbook) => new(
        OfficeErrorCode.WorkbookNeverSaved,
        $"Книга '{workbook}' ещё ни разу не сохранялась на диск.",
        "Сохраните её в Excel вручную или создайте файл через excel_file_create_workbook.");

    public static OfficeMcpException InvalidName(string name, string reason) => new(
        OfficeErrorCode.InvalidName,
        $"Некорректное имя '{name}': {reason}.",
        "Имя: буквы/цифры/._\\, начинается с буквы или _, не похоже на ссылку A1/R1C1, без пробелов.");

    public static OfficeMcpException NameNotFound(string name) => new(
        OfficeErrorCode.NameNotFound,
        $"Имя '{name}' не найдено среди именованных диапазонов книги.",
        "Получите список имён через excel_file_list_names или excel_live_list_names.");

    public static OfficeMcpException WordNotInstalled() => new(
        OfficeErrorCode.WordNotInstalled,
        "Word не установлен на этом компьютере: живые операции (word_live_*) недоступны.",
        "Используйте файловые инструменты word_file_* — они работают без установленного Office.");

    public static OfficeMcpException WordLaunchFailed(Exception inner) => new(
        OfficeErrorCode.WordLaunchFailed,
        "Не удалось запустить Word через COM.",
        "Проверьте установку Office; для работы без Word используйте word_file_*.",
        inner);

    public static OfficeMcpException WordNotRunning() => new(
        OfficeErrorCode.WordNotRunning,
        "Word не запущен: нет открытых документов.",
        "Откройте документ через word_live_open_document или используйте word_file_*.");

    public static OfficeMcpException DocumentNotOpen(string document) => new(
        OfficeErrorCode.DocumentNotOpen,
        $"Документ '{document}' не открыт в Word.",
        "Откройте его через word_live_open_document или используйте word_file_* для файла на диске.");

    public static OfficeMcpException FileLockedByWord(string path) => new(
        OfficeErrorCode.FileLockedByWord,
        $"Файл '{path}' заблокирован другим процессом (вероятно, открыт в Word).",
        "Используйте живые инструменты word_live_* для работы с открытым документом.");

    public static OfficeMcpException DocumentNeverSaved(string document) => new(
        OfficeErrorCode.DocumentNeverSaved,
        $"Документ '{document}' ещё ни разу не сохранялся на диск.",
        "Сохраните его в Word вручную или создайте файл через word_file_create_document.");

    public static OfficeMcpException WordFileNotFound(string path) => new(
        OfficeErrorCode.FileNotFound,
        $"Файл '{path}' не найден.",
        "Проверьте путь или создайте документ через word_file_create_document.");

    public static OfficeMcpException WordFileAlreadyExists(string path) => new(
        OfficeErrorCode.FileAlreadyExists,
        $"Файл '{path}' уже существует.",
        "Выберите другой путь или работайте с существующим файлом через word_file_read_text / word_live_open_document.");
}
