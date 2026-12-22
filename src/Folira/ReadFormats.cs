namespace Folira;

// The file families the read tools (inspect, read, search, find_rows, compare) understand.
// A .csv/.tsv file belongs to the workbook family: WorkbookReader reads it as one worksheet.
// .xlsm and .docm are read directly like .xlsx and .docx (macros are never read or run);
// .xls, .xlsb and .doc are read through an Office-converted snapshot (LegacyConversions). HTML
// (.htm/.html, or saved as .xls/.xlsb/.doc by a web application) belongs to the Word family: it
// is read as a document through a snapshot converted without Office (HtmlConversion). A call with
// workbook arguments (ranges, sheet, sheets, find_rows, ...) reads its tables as worksheets
// instead (HtmlSheets); ReadTools.cs decides that per call.
public enum ReadFormat { Workbook, Word }

// The one place where a read tool decides which reader family handles a file: from the
// extension, and for .xls/.xlsb from the first bytes too (HTML is read as a document). A new
// readable format adds its extension here and, where it differs from an existing family, a
// branch in ReadTools.cs.
public static class ReadFormats
{
    public const string Supported = ".xlsx, .xlsm, .xls, .xlsb, .docx, .docm, .doc, .htm, .html, .csv and .tsv";
    public const string Workbooks = ".xlsx, .xlsm, .xls, .xlsb, .csv and .tsv";

    // supported names what the calling tool accepts in an unsupported_format refusal.
    public static ReadFormat Of(string path, string supported = Supported) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".xls" or ".xlsb" => LegacyConversions.IsHtml(path) ? ReadFormat.Word : ReadFormat.Workbook,
        ".xlsx" or ".xlsm" or ".csv" or ".tsv" => ReadFormat.Workbook,
        ".docx" or ".docm" or ".doc" or ".htm" or ".html" => ReadFormat.Word,
        _ => throw Contract.UnsupportedFormat(path, supported),
    };

    // How refusals name the file type of the request.
    public static string Describe(ReadFormat format, string path)
    {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        string kind = format == ReadFormat.Word ? (LegacyConversions.IsHtml(path) ? "an HTML document" : "a Word document") : extension == ".csv" ? "a CSV file" : extension == ".tsv" ? "a TSV file" : "a workbook";
        return kind + " (" + extension + ")";
    }

    // One call reads HTML as a document or its tables as sheets: mixed arguments are refused with this.
    public const string HtmlAction = "This file is HTML. Read it as a document (read with startBlock and count) or read its tables as sheets table1, table2, ... (ranges, sheet, sheets, find_rows); do not mix both in one call. inspect lists the tables in source.tables.";

    // How refusals name an HTML file in a call that reads its tables as sheets.
    public static string HtmlTables(string path) => "the tables of " + Describe(ReadFormat.Word, path);

    // .csv and .tsv: delimited text read as one worksheet named csv.
    public static bool IsDelimited(string path) => DelimitedText.Is(path);

    // Macro-enabled OpenXML read directly; inspect reports whether macros are present.
    public static bool IsMacroEnabled(string path) => Path.GetExtension(path).ToLowerInvariant() is ".xlsm" or ".docm";

    // An argument that belongs to another file type (or another part) is refused, never
    // ignored: a caller that set it expected an effect it would not get.
    internal static void Refuse(string target, string action, params (string Name, bool Set)[] arguments)
    {
        foreach (var (name, set) in arguments)
            if (set)
                throw new InputException($"{name} does not apply to {target}.", action);
    }
}
