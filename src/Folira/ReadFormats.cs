namespace Folira;

// The file families the read tools (inspect, read, search, find_rows, compare) understand.
// A .csv/.tsv file belongs to the workbook family: WorkbookReader reads it as one worksheet.
// .xlsm and .docm are read directly like .xlsx and .docx (macros are never read or run);
// .xls, .xlsb and .doc are read through an Office-converted snapshot (LegacyConversions).
public enum ReadFormat { Workbook, Word }

// The one place where a read tool decides, from the file extension, which reader family
// handles a file. A new readable format adds its extension here and, where it differs from
// an existing family, a branch in ReadTools.cs.
public static class ReadFormats
{
    public const string Supported = ".xlsx, .xlsm, .xls, .xlsb, .docx, .docm, .doc, .csv and .tsv";
    public const string Workbooks = ".xlsx, .xlsm, .xls, .xlsb, .csv and .tsv";

    // supported names what the calling tool accepts in an unsupported_format refusal.
    public static ReadFormat Of(string path, string supported = Supported) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".xlsx" or ".xlsm" or ".xls" or ".xlsb" or ".csv" or ".tsv" => ReadFormat.Workbook,
        ".docx" or ".docm" or ".doc" => ReadFormat.Word,
        _ => throw Contract.UnsupportedFormat(path, supported),
    };

    // How refusals name the file type of the request.
    public static string Describe(ReadFormat format, string path)
    {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        string kind = format == ReadFormat.Word ? "a Word document" : extension == ".csv" ? "a CSV file" : extension == ".tsv" ? "a TSV file" : "a workbook";
        return kind + " (" + extension + ")";
    }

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
