using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// tabular-test: .csv/.tsv read as one text-only worksheet named csv (encodings, delimiters,
// quoting, ragged and empty files, refusals, limits, a large generated file) and the soft
// page budget of non-range reads. Synthetic fixtures only; Office is never started.
public static class TabularVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static JsonElement Data(CallToolResult value)
    {
        using var doc = JsonDocument.Parse(value.Content.OfType<TextContentBlock>().First().Text);
        if (value.IsError == true) throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }
    static JsonElement Page(CallToolResult value) => Data(value).GetProperty("result");
    static JsonElement Items(CallToolResult value) => Page(value).GetProperty("items");
    static (string? Code, string Message, string Action) Problem(CallToolResult value)
    {
        using var doc = JsonDocument.Parse(value.Content.OfType<TextContentBlock>().First().Text);
        if (value.IsError != true) return (null, "", "");
        var error = doc.RootElement.GetProperty("error");
        return (error.GetProperty("code").GetString(), error.GetProperty("message").GetString() ?? "", error.GetProperty("action").GetString() ?? "");
    }
    static void Refused(CallToolResult value, string code, string label, params string[] named)
    {
        var (actual, message, action) = Problem(value);
        Check(actual == code && named.All(n => message.Contains(n, StringComparison.Ordinal) || action.Contains(n, StringComparison.Ordinal)), $"{label}: {code} naming {string.Join(", ", named)} ({actual}: {message} {action})");
    }
    static int TextBytes(CallToolResult value) => Encoding.UTF8.GetByteCount(value.Content.OfType<TextContentBlock>().First().Text);
    static string Revision(string path) { using var stream = File.OpenRead(path); return "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant(); }
    static string Write(string directory, string name, byte[] bytes) { string path = Path.Combine(directory, name); File.WriteAllBytes(path, bytes); return path; }
    // With the encoding's byte order mark, if it has one (GetBytes alone never writes it).
    static string Write(string directory, string name, string text, Encoding? encoding = null)
    {
        encoding ??= new UTF8Encoding(false);
        return Write(directory, name, [.. encoding.GetPreamble(), .. encoding.GetBytes(text)]);
    }
    // values of one table row, as text (null for blank).
    static string?[] Values(JsonElement row) => row.GetProperty("values").EnumerateArray().Select(v => v.ValueKind == JsonValueKind.Null ? null : v.GetString()).ToArray();

    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh tabular evidence directory");
        Directory.CreateDirectory(directory);
        string files = Path.Combine(directory, "files");
        Directory.CreateDirectory(files);
        var policy = new FilePolicy([files]);
        using var tools = new Tools(policy);
        JsonElement Inspect(string path, CsvOptions? csv = null) => Items(tools.Inspect(path, csv: csv).Result)[0];
        CallToolResult ReadRange(string path, string range, CsvOptions? csv = null, string format = "table") => tools.Read(path, ranges: [new RangeSelection(null, range)], format: format, csv: csv).Result;
        JsonElement Rows(string path, string range, CsvOptions? csv = null) => Items(ReadRange(path, range, csv));

        // Semicolons with decimal commas, leading zeros, a quoted line break and doubled quotes; UTF-8 without BOM, CRLF.
        string semicolon = Write(files, "semicolon.csv", "Id;Name;Amount;Date;Note\r\n00123;\"Müller, Anna\";1,5;2026-01-31;\"Line one\r\nline two\"\r\n00456;\"He said \"\"hi\"\"\";1.234,50;31.01.2026;plain\r\n");
        var info = Inspect(semicolon);
        var dialect = info.GetProperty("csv");
        Check(info.GetProperty("sheet").GetString() == "csv" && dialect.GetProperty("delimiter").GetString() == ";" && dialect.GetProperty("delimiterSource").GetString() == "detected"
            && dialect.GetProperty("encoding").GetString() == "utf-8" && dialect.GetProperty("encodingSource").GetString() == "detected", "inspect detects ; over decimal commas and UTF-8 without BOM: " + info);
        Check(info.GetProperty("records").GetInt32() == 3 && info.GetProperty("storedCellArea").GetString() == "A1:E3" && info.GetProperty("storedCellCount").GetInt32() == 15, "a quoted line break stays inside one record; area A1:E3");
        var rows = Rows(semicolon, "A1:E3");
        Check(Values(rows[1]).SequenceEqual(["00123", "Müller, Anna", "1,5", "2026-01-31", "Line one\r\nline two"]), "values stay text exactly as stored: leading zeros, decimal commas, dates, the quoted CRLF");
        Check(Values(rows[2])[1] == "He said \"hi\"" && Values(rows[2])[2] == "1.234,50" && rows[2].GetProperty("row").GetInt32() == 3, "doubled quotes decode to one quote; row is the record number");
        Check(rows[1].GetProperty("values")[2].ValueKind == JsonValueKind.String && !rows[1].TryGetProperty("notes", out _) && !rows[1].TryGetProperty("formats", out _), "no number inference: 1,5 is a JSON string without notes or formats");
        var metadata = Page(ReadRange(semicolon, "A1:B1")).GetProperty("metadata");
        Check(metadata.GetProperty("csv").GetProperty("delimiter").GetString() == ";" && metadata.GetProperty("selections")[0].GetProperty("locatorPrefix").GetString() == "csv#", "read metadata names the dialect and the csv# locator prefix");
        var compact = Items(ReadRange(semicolon, "A2", format: "compact"))[0].GetProperty("cell");
        Check(compact.GetProperty("ValueType").GetString() == "string" && compact.GetProperty("Value").GetString() == "00123" && !compact.TryGetProperty("NumberFormatAbsent", out _) && !compact.TryGetProperty("RawValue", out _), "compact CSV cell: string, value only: " + compact);
        var detailed = Items(ReadRange(semicolon, "B2", format: "detailed"))[0];
        Check(detailed.GetProperty("locator").GetString() == "csv#B2" && detailed.GetProperty("sheet").GetString() == "csv", "detailed CSV cell locator csv#B2");
        Check(Items(tools.Read(semicolon, ranges: [new RangeSelection("csv", "A1")]).Result)[0].GetProperty("values")[0].GetString() == "Id", "the sheet may be named csv explicitly");
        Refused(tools.Read(semicolon, ranges: [new RangeSelection("Sheet1", "A1")]).Result, "sheet_not_found", "another sheet name is refused naming csv", "\"csv\"");

        // UTF-8 with BOM, comma, LF.
        string bom = Write(files, "bom.csv", "Name,City\nZoë,Köln\n", new UTF8Encoding(true));
        dialect = Inspect(bom).GetProperty("csv");
        Check(dialect.GetProperty("encoding").GetString() == "utf-8" && dialect.GetProperty("encodingSource").GetString() == "bom" && dialect.GetProperty("delimiter").GetString() == ",", "UTF-8 BOM is detected: " + dialect);
        Check(Values(Rows(bom, "A1:B2")[0])[0] == "Name" && Values(Rows(bom, "A1:B2")[1]).SequenceEqual(["Zoë", "Köln"]), "the BOM is not part of the first value");

        // UTF-16 LE and BE with BOM; tab-separated inside a .csv.
        string utf16 = Write(files, "utf16.csv", "Kode\tNama\r\n001\tJoão\r\n", new UnicodeEncoding(false, true));
        string utf16be = Write(files, "utf16be.csv", "Kode\tNama\r\n001\tJoão\r\n", new UnicodeEncoding(true, true));
        foreach (var (path, name) in new[] { (utf16, "utf-16le"), (utf16be, "utf-16be") })
        {
            dialect = Inspect(path).GetProperty("csv");
            Check(dialect.GetProperty("encoding").GetString() == name && dialect.GetProperty("encodingSource").GetString() == "bom" && dialect.GetProperty("delimiter").GetString() == "\t", name + " BOM and a detected tab");
            Check(Values(Rows(path, "A2:B2")[0]).SequenceEqual(["001", "João"]), name + " values decode");
        }
        // UTF-16 without BOM is not guessed: its NUL bytes refuse it, csv.encoding reads it.
        string utf16Bare = Write(files, "utf16-bare.csv", "a,b\r\n1,2\r\n", new UnicodeEncoding(false, false));
        Refused(tools.Inspect(utf16Bare).Result, "invalid_document", "UTF-16 without BOM is refused as binary", "NUL", "utf-16le");
        Check(Values(Rows(utf16Bare, "A2:B2", new CsvOptions { Encoding = "utf-16le" })[0]).SequenceEqual(["1", "2"]) && Inspect(utf16Bare, new CsvOptions { Encoding = "utf-16le" }).GetProperty("csv").GetProperty("encodingSource").GetString() == "override", "csv.encoding utf-16le reads BOM-less UTF-16");

        // Windows-1252: invalid as UTF-8, so assumed.
        var cp1252 = CodePagesEncodingProvider.Instance.GetEncoding(1252)!;
        string legacy = Write(files, "legacy.csv", "Item;Price\r\nCafé;€5\r\n", cp1252);
        dialect = Inspect(legacy).GetProperty("csv");
        Check(dialect.GetProperty("encoding").GetString() == "windows-1252" && dialect.GetProperty("encodingSource").GetString() == "assumed", "invalid UTF-8 falls back to Windows-1252, reported as assumed");
        Check(Values(Rows(legacy, "A2:B2")[0]).SequenceEqual(["Café", "€5"]), "Windows-1252 bytes decode (é, €)");
        Refused(tools.Inspect(legacy, csv: new CsvOptions { Encoding = "utf-8" }).Result, "invalid_document", "csv.encoding utf-8 on non-UTF-8 bytes is refused", "not valid utf-8");
        Refused(tools.Inspect(bom, csv: new CsvOptions { Encoding = "windows-1252" }).Result, "invalid_document", "an override that conflicts with the BOM is refused", "byte order mark");

        // Excel sep= line: names the delimiter and is not a record.
        string sep = Write(files, "sep.csv", "sep=|\r\nA|B,C\r\n1|2,5\r\n");
        info = Inspect(sep);
        Check(info.GetProperty("csv").GetProperty("delimiter").GetString() == "|" && info.GetProperty("csv").GetProperty("delimiterSource").GetString() == "sepLine" && info.GetProperty("csv").GetProperty("sepLine").GetBoolean() && info.GetProperty("records").GetInt32() == 2, "sep=| is honoured and skipped");
        Check(Values(Rows(sep, "A1:B2")[0]).SequenceEqual(["A", "B,C"]), "record 1 follows the sep line");

        // Ragged rows, empty file, header only, single column, CR-only, no trailing newline.
        string ragged = Write(files, "ragged.csv", "a,b,c\n1\n1,2,3,4\n\nlast,,x");
        info = Inspect(ragged);
        Check(info.GetProperty("records").GetInt32() == 5 && info.GetProperty("storedCellArea").GetString() == "A1:D5" && info.GetProperty("storedCellCount").GetInt32() == 10, "ragged rows, an empty line and a last record without newline: " + info);
        rows = Rows(ragged, "A1:D5");
        Check(Values(rows[1]).SequenceEqual(["1", null, null, null]) && Values(rows[2])[3] == "4" && Values(rows[3]).All(v => v is null) && Values(rows[4]).SequenceEqual(["last", null, "x", null]), "short rows read blank, long rows keep their extra field, empty fields are blank");
        string empty = Write(files, "empty.csv", []);
        info = Inspect(empty);
        Check(info.GetProperty("records").GetInt32() == 0 && info.GetProperty("storedCellCount").GetInt32() == 0 && (!info.TryGetProperty("storedCellArea", out var area) || area.ValueKind == JsonValueKind.Null), "an empty file has no records and no area");
        Check(Inspect(empty).GetProperty("csv").GetProperty("delimiterSource").GetString() == "assumed" && Values(Rows(empty, "A1:B1")[0]).All(v => v is null), "an empty file reads blank with an assumed delimiter");
        string header = Write(files, "header.csv", "Key;Value");
        Check(Inspect(header).GetProperty("records").GetInt32() == 1 && Inspect(header).GetProperty("csv").GetProperty("delimiter").GetString() == ";", "header only, no newline: one record");
        var none = Items(tools.FindRows(header, ["csv"], "Key", "x", ["Value"]).Result);
        Check(none[0].GetProperty("status").GetString() == "key_not_found" && none.GetArrayLength() == 1, "find_rows on a header-only file finds the header and no key");
        string single = Write(files, "single.csv", "alpha\nbeta, gamma\ndelta\n");
        info = Inspect(single);
        Check(info.GetProperty("csv").GetProperty("delimiterSource").GetString() == "assumed" && info.GetProperty("storedCellArea").GetString() == "A1:B3", "no delimiter found in most records: , is assumed: " + info);
        Check(Values(Rows(single, "A2:B2")[0]).SequenceEqual(["beta", " gamma"]), "the assumed comma still splits where a comma appears");
        string cr = Write(files, "cr.csv", "a,b\r1,2\r3,4");
        Check(Inspect(cr).GetProperty("records").GetInt32() == 3 && Values(Rows(cr, "A3:B3")[0]).SequenceEqual(["3", "4"]), "CR-only line endings separate records");
        string lf = Write(files, "lf.csv", "a,b\n1,2\n");
        Check(Inspect(lf).GetProperty("records").GetInt32() == 2, "a trailing newline does not add a record");

        // TSV defaults to tab even when the values contain commas and semicolons.
        string tsv = Write(files, "data.tsv", "Name\tNote\nA\t1,2;3\n");
        dialect = Inspect(tsv).GetProperty("csv");
        Check(dialect.GetProperty("delimiter").GetString() == "\t" && dialect.GetProperty("delimiterSource").GetString() == "extension" && Values(Rows(tsv, "A2:B2")[0])[1] == "1,2;3", ".tsv uses tab");
        Check(tools.Inspect(tsv).Result.Content.OfType<TextContentBlock>().First().Text.Contains("\"delimiter\":\"\\t\""), "the tab delimiter is reported as \\t");

        // Malformed quoting: precise invalid_document errors with the record number; nothing repaired.
        Refused(tools.Inspect(Write(files, "unterminated.csv", "a,b\n1,\"open\n2,3\n")).Result, "invalid_document", "an unterminated quote is refused", "record 2", "field 2", "not closed");
        // A quote that does not start a field is literal text, with delimiter detection on, followed by a quoted field.
        foreach (char d in new[] { ';', ',' })
        {
            string quoted = Write(files, $"inch{(d == ';' ? "-semicolon" : "-comma")}.csv", $"Item{d}Qty{d}Note\nPipa 5\" baja{d}10{d}\"a{d} \"\"b\"\"\"\n5\" pipe{d}2{d}x\nTube 3\"{d}4{d}\"q\"\nRod{d}7\"{d}\"\"\"\"\n");
            var inch = Inspect(quoted);
            Check(inch.GetProperty("csv").GetProperty("delimiter").GetString() == d.ToString() && inch.GetProperty("csv").GetProperty("delimiterSource").GetString() == "detected" && inch.GetProperty("records").GetInt32() == 5,
                $"a quote inside an unquoted field does not hide the detected {d} delimiter: " + inch);
            var inches = Rows(quoted, "A1:C5");
            Check(Values(inches[1]).SequenceEqual(["Pipa 5\" baja", "10", $"a{d} \"b\""]), $"a quote in the middle of an unquoted field is literal, the quoted field after it decodes ({d})");
            Check(Values(inches[2]).SequenceEqual(["5\" pipe", "2", "x"]) && Values(inches[3]).SequenceEqual(["Tube 3\"", "4", "q"]) && Values(inches[4]).SequenceEqual(["Rod", "7\"", "\""]),
                $"a quote at the start and at the end of an unquoted field is literal text exactly as stored ({d})");
        }
        Refused(tools.Read(Write(files, "afterquote.csv", "a,b\n1,2\n\"abc\"def,3\n"), ranges: [new RangeSelection(null, "A1")]).Result, "invalid_document", "text after a closing quote is refused even for a range before it", "record 3", "field 1", "closing quote");
        // One NUL in text is padding: dropped and reported, not refused as binary.
        string oneNul = Write(files, "one-nul.csv", "a,b\n1,2\0x\n");
        Check(Inspect(oneNul).GetProperty("csv").GetProperty("nulCharacters").GetInt64() == 1 && Values(Rows(oneNul, "A2:B2")[0]).SequenceEqual(["1", "2x"]), "a single NUL inside a field is dropped and reported");
        Refused(tools.Inspect(Write(files, "zip.csv", File.ReadAllBytes(Fixture(files)))).Result, "invalid_document", "a workbook renamed to .csv is refused as binary", "NUL");

        // A CSV that Excel-like programs hold open for writing is read from a private copy of its saved version.
        string heldRevision = Revision(semicolon);
        foreach (var share in new[] { FileShare.Read, FileShare.ReadWrite })
        {
            using var holder = File.Open(semicolon, FileMode.Open, FileAccess.ReadWrite, share);
            var held = tools.Read(semicolon, ranges: [new RangeSelection(null, "A1:B2")]).Result;
            var heldSource = held.IsError == true ? default : Data(held).GetProperty("source");
            Check(held.IsError != true && heldSource.GetProperty("openElsewhere").GetString() == SourceLease.OpenElsewhereNote && heldSource.GetProperty("revision").GetString() == heldRevision
                && Values(Items(held)[1]).SequenceEqual(["00123", "Müller, Anna"]),
                $"a CSV held open for writing with FileShare.{share} is read from a private copy and says so: " + (held.IsError == true ? Problem(held).Message : ""));
            Check(!policy.InternalDirectories.Any(), $"the private copy of the open CSV is removed after the read (FileShare.{share})");
        }
        Check(!Data(tools.Read(semicolon, ranges: [new RangeSelection(null, "A1")]).Result).GetProperty("source").TryGetProperty("openElsewhere", out _), "a closed CSV is read directly again");

        // csv override and its validation.
        var oneColumn = Rows(bom, "A1:B2", new CsvOptions { Delimiter = ";" });
        Check(Values(oneColumn[0]).SequenceEqual(["Name,City", null]) && Values(oneColumn[1])[0] == "Zoë,Köln", "csv.delimiter overrides detection");
        Check(Inspect(bom, new CsvOptions { Delimiter = ";" }).GetProperty("csv").GetProperty("delimiterSource").GetString() == "override", "inspect reports the override");
        var wrongDelimiter = Rows(semicolon, "A1:B2", new CsvOptions { Delimiter = "," });
        Check(Values(wrongDelimiter[0]).SequenceEqual(["Id;Name;Amount;Date;Note", null]) && Values(wrongDelimiter[1]).SequenceEqual(["00123;\"Müller", " Anna\";1"]),
            "a wrong delimiter override is not repaired: a quote that does not start a field stays literal, so the fields are split as stored");
        Check(Inspect(tsv, new CsvOptions { Delimiter = "tab" }).GetProperty("csv").GetProperty("delimiter").GetString() == "\t", "csv.delimiter accepts tab");
        Refused(tools.Inspect(semicolon, csv: new CsvOptions { Delimiter = ";;" }).Result, "invalid_input", "a two-character delimiter is refused", "csv.delimiter");
        Refused(tools.Inspect(semicolon, csv: new CsvOptions { Delimiter = "\"" }).Result, "invalid_input", "a quote delimiter is refused", "csv.delimiter");
        Refused(tools.Inspect(semicolon, csv: new CsvOptions { Encoding = "latin-9" }).Result, "invalid_input", "an unknown encoding is refused", "csv.encoding");
        string book = Fixture(files);
        Refused(tools.Inspect(book, csv: new CsvOptions { Delimiter = ";" }).Result, "invalid_input", "csv on a workbook is refused", "csv", "workbook (.xlsx)");
        Refused(tools.Search(book, "x", csv: new CsvOptions()).Result, "invalid_input", "csv on a workbook search is refused", "csv");

        // The csv override is part of the continuation query.
        var first = Page(tools.Read(semicolon, ranges: [new RangeSelection(null, "A1:A3")], pageSize: 1, csv: new CsvOptions { Delimiter = ";" }).Result);
        string next = first.GetProperty("pagination").GetProperty("next").GetString()!;
        Refused(tools.Read(semicolon, ranges: [new RangeSelection(null, "A1:A3")], pageSize: 1, continuation: next).Result, "invalid_cursor", "a continuation is bound to its csv override");
        Check(Values(Page(tools.Read(semicolon, ranges: [new RangeSelection(null, "A1:A3")], pageSize: 1, continuation: next, csv: new CsvOptions { Delimiter = ";" }).Result).GetProperty("items")[0])[0] == "00123", "the same csv override continues");

        // find_rows, search and compare share the workbook logic.
        var found = Items(tools.FindRows(semicolon, ["csv"], "Id", "00123", ["Name", "Amount"]).Result);
        Check(found[0].GetProperty("status").GetString() == "unique_key" && found[1].GetProperty("values").GetProperty("Name").GetString() == "Müller, Anna" && found[1].GetProperty("values").GetProperty("Amount").GetString() == "1,5", "find_rows matches the stored text key 00123");
        Check(Items(tools.FindRows(semicolon, ["csv"], "Id", "123", ["Name"]).Result)[0].GetProperty("status").GetString() == "key_not_found", "find_rows does not infer 123 from 00123");
        Check(Items(tools.FindRows(semicolon, ["csv"], "name", "müller, anna", ["Amount"], headerMatch: "caseInsensitive", keyMatch: "caseInsensitive").Result)[0].GetProperty("status").GetString() == "unique_key", "find_rows loose matching works on CSV");
        Refused(tools.FindRows(semicolon, ["csv"], "Date", "2026-01-31", ["Id"], keyType: "date").Result, "invalid_input", "keyType=date is refused for CSV", "keyType=date", "CSV file (.csv)");
        var hits = Items(tools.Search(semicolon, "müller").Result);
        Check(hits[0].GetProperty("matchCount").GetInt32() == 1 && hits[0].GetProperty("replaceableCount").GetInt32() == 0 && hits[1].GetProperty("locator").GetString() == "csv#B2" && hits[1].GetProperty("rowLocator").GetString() == "csv#row:2", "search finds CSV text with csv# locators; nothing is replaceable");
        Check(Items(tools.Search(semicolon, "LINE TWO").Result)[0].GetProperty("matchCount").GetInt32() == 1, "search reaches text after a quoted line break");
        string changed = Write(files, "changed.csv", File.ReadAllText(semicolon).Replace("1.234,50", "1.234,51"));
        Check(Items(tools.Compare(semicolon, semicolon, new RangeSelection(null, "A1:E3"), new RangeSelection(null, "A1:E3")).Result).GetArrayLength() == 0, "compare of a CSV file with itself finds no differences");
        var diff = Items(tools.Compare(semicolon, changed, new RangeSelection(null, "A1:E3"), new RangeSelection(null, "A1:E3")).Result);
        Check(diff.GetArrayLength() == 1 && diff[0].GetProperty("left").GetProperty("address").GetString() == "C3", "compare finds the one changed CSV field");
        Check(Items(tools.Compare(semicolon, book, new RangeSelection(null, "A1:A1"), new RangeSelection("Data", "A1:A1")).Result).GetArrayLength() >= 0, "a CSV file can be compared with a workbook");

        // Workbook-only parts and options are refused or reported truthfully.
        Refused(tools.Inspect(semicolon, "structures").Result, "invalid_input", "inspect detail=structures is refused for CSV", "detail=structures", "CSV file (.csv)");
        Refused(tools.Read(semicolon, "comments").Result, "invalid_input", "read part=comments is refused for CSV", "part=comments", "CSV file (.csv)");
        Refused(tools.Read(semicolon, ranges: [new RangeSelection(null, "A1")], startBlock: 2).Result, "invalid_input", "Word arguments are refused for CSV", "startBlock", "CSV file (.csv)");
        Refused(tools.Compare(semicolon, WordFixture(files, "a.docx", 1, 10)).Result, "invalid_input", "compare of CSV and Word is refused", "same type");

        // Write, native and render tools keep refusing CSV, with the read hint.
        string revision = Revision(semicolon);
        string output = Path.Combine(files, "out.xlsx");
        var writes = new (string Tool, CallToolResult Result)[]
        {
            ("create_working_copy", await tools.CreateWorkingCopy(semicolon, Path.Combine(files, "copy.csv"), revision)),
            ("edit_workbook", await tools.EditWorkbook(semicolon, output, revision, new WorkbookInput([]))),
            ("append_rows", await tools.AppendRows(semicolon, output, revision, "csv", [])),
            ("replace_values", await tools.ReplaceValues(semicolon, output, revision, "a", "b", 1)),
            ("restructure_workbook", await tools.RestructureWorkbook(semicolon, output, revision, [new RestructureOperation("addSheet", name: "New")])),
            ("read_native_range", await tools.ReadNativeRange(semicolon, "csv", "A1:B2")),
            ("recalculate_workbook", await tools.RecalculateWorkbook(semicolon, output, "csv", "A1:B2")),
            ("render_range", await tools.RenderRange(semicolon, "csv", "A1:B2")),
            ("export_pdf", await tools.ExportPdf(semicolon, Path.Combine(files, "out.pdf"))),
        };
        foreach (var (tool, result) in writes)
        {
            var (code, message, action) = Problem(result);
            Check(code == "unsupported_format" && action.Contains("Reading .csv and .tsv files is supported", StringComparison.Ordinal), $"{tool} refuses CSV with the read hint ({code}: {message} {action})");
        }
        Check(revision == Revision(semicolon) && !File.Exists(output), "refused writes leave the CSV file unchanged and create nothing");

        // Limits: records and fields; refused clearly, never partial. The limits are 100000000 records
        // and 2000000000 fields; they are lowered here to the former values to reach them with small files.
        var sb = new StringBuilder();
        DelimitedText.MaxRecords = 1_048_576;
        try
        {
            for (int i = 0; i <= DelimitedText.MaxRecords; i++) sb.Append("1\n");
            Refused(tools.Read(Write(files, "rows.csv", sb.ToString()), ranges: [new RangeSelection(null, "A1")]).Result, "scan_limit", "more than the record limit (lowered to 1048576) is refused even for a range at the top", "1048576 records");
        }
        finally { DelimitedText.MaxRecords = DelimitedText.RecordLimit; }
        sb.Clear();
        DelimitedText.MaxFields = 10_000_000;
        try
        {
            for (int i = 0; i < 1_000_000; i++) sb.Append(",,,,,,,,,,\n");
            Refused(tools.Inspect(Write(files, "fields.csv", sb.ToString())).Result, "scan_limit", "more than the field limit (lowered to 10000000) is refused", "10000000 fields");
        }
        finally { DelimitedText.MaxFields = DelimitedText.FieldLimit; }
        sb.Clear();
        Refused(tools.Inspect(Write(files, "wide.csv", new string(',', DelimitedText.MaxColumns) + "\n")).Result, "scan_limit", "more than 16384 fields in a record is refused", "16384");
        Refused(tools.Inspect(Write(files, "long.csv", "a\n" + new string('x', 64001) + "\n")).Result, "item_limit", "a field above 64000 characters is refused", "64000");

        NulPadding(tools, files, semicolon);
        await ProtocolAsync(directory, files, semicolon);
        SoftBudget(tools, files);
        await LargeAsync(directory);
        await IndexedAsync(directory);
    }

    // Sparse NUL padding is read as if the NULs were not there and reported; NULs in the pattern of
    // binary data or UTF-16 are refused, wherever in the file they start.
    static void NulPadding(Tools tools, string files, string clean)
    {
        JsonElement Csv(string path, CsvOptions? csv = null) => Items(tools.Inspect(path, csv: csv).Result)[0].GetProperty("csv");
        JsonElement Rows(string path, string range) => Items(tools.Read(path, ranges: [new RangeSelection(null, range)]).Result);
        const string N = "\0\0\0";

        // Every position: unquoted and quoted fields, fields of NULs only, around quotes, line breaks and the end.
        string[] lines =
        [
            "Id,Start,Middle,End,Other",
            $"1,{N}alpha,al{N}pha,alpha{N},x",
            $"2,\"{N}be,ta\",\"be{N},ta\",\"be,ta{N}\",x",
            $"3,{N},\"{N}\",,x",
            $"4,{N}\"q,r\",\"q\"{N},\"a\"\0\"b\",{N}",
            $"{N}5,\"two{N}\r\0\nlines\",7{N}.5,00{N}1,x{N}",
            string.Concat(Enumerable.Repeat("filler text ", 12)),
        ];
        string text = string.Join("\r\n", lines) + "\r\0\n" + N;
        string places = Write(files, "nul-places.csv", text);
        var info = Items(tools.Inspect(places).Result)[0];
        Check(info.GetProperty("csv").GetProperty("nulCharacters").GetInt64() == text.Count(c => c == '\0') && info.GetProperty("records").GetInt32() == 7, "inspect counts every NUL; NULs in and after the last line break add no record: " + info);
        var rows = Rows(places, "A1:E7");
        Check(Values(rows[1]).SequenceEqual(["1", "alpha", "alpha", "alpha", "x"]), "NULs at the start, middle and end of unquoted fields are dropped");
        Check(Values(rows[2]).SequenceEqual(["2", "be,ta", "be,ta", "be,ta", "x"]), "NULs at the start, middle and end of quoted fields are dropped; the delimiter stays quoted");
        Check(Values(rows[3]).SequenceEqual(["3", null, null, null, "x"]), "a field of NULs only is blank, quoted or not");
        Check(Values(rows[4]).SequenceEqual(["4", "q,r", "q", "a\"b", null]), "NULs before, after and between quotes do not change the quoting");
        Check(Values(rows[5]).SequenceEqual(["5", "two\r\nlines", "7.5", "001", "x"]), "NULs around a quoted line break and at the start and end of a record are dropped");
        string stripped = Write(files, "nul-stripped.csv", text.Replace("\0", ""));
        Check(Items(tools.Inspect(stripped).Result)[0].GetProperty("storedCellCount").GetInt64() == info.GetProperty("storedCellCount").GetInt64() && Rows(stripped, "A1:E7").GetRawText() == rows.GetRawText(), "the file reads exactly like the same file without NULs");
        Refused(tools.Inspect(Write(files, "nul-quote.csv", $"Key,Description\n1,\"x{N}\"y\n")).Result, "invalid_document", "malformed quoting next to NULs keeps its error", "record 2", "field 2", "closing quote");
        Refused(tools.Inspect(Write(files, "nul-open.csv", $"Key,Description\n1,\"x{N}\n")).Result, "invalid_document", "an open quote after NULs keeps its error", "record 2", "not closed");
        string sep = Write(files, "nul-sep.csv", $"sep=;\r\nA;B,C\r\n{N}1;2,5\r\n");
        Check(Csv(sep).GetProperty("delimiterSource").GetString() == "sepLine" && Values(Rows(sep, "A2:B2")[0]).SequenceEqual(["1", "2,5"]), "a sep= line still names the delimiter");
        string utf16 = Write(files, "nul-utf16.csv", $"Kode;Nama;Kota\r\n001;{N}João;Köln und so weiter\r\n", new UnicodeEncoding(false, true));
        Check(Csv(utf16).GetProperty("nulCharacters").GetInt64() == 3 && Values(Rows(utf16, "A2:B2")[0]).SequenceEqual(["001", "João"]), "padding in real UTF-16 counts characters, not zero bytes");

        // Every result that dropped NULs says so; results of clean files are unchanged.
        long? Reported(CallToolResult result) => Page(result).TryGetProperty("metadata", out var m) && m.TryGetProperty("csv", out var c) && c.TryGetProperty("nulCharacters", out var n) ? n.GetInt64() : null;
        long total = text.Count(c => c == '\0');
        Check(Reported(tools.Read(places, ranges: [new RangeSelection(null, "A1")]).Result) == total, "read reports the NULs of the file in metadata.csv");
        var search = tools.Search(places, "alpha", match: "exact").Result;
        Check(Items(search)[0].GetProperty("matchCount").GetInt32() == 3 && Reported(search) == total, "search matches text next to NULs exactly and reports them");
        var find = tools.FindRows(places, ["csv"], "Id", "5", ["Middle", "End"]).Result;
        Check(Items(find)[0].GetProperty("status").GetString() == "unique_key" && Items(find)[1].GetProperty("values").GetProperty("End").GetString() == "001" && Reported(find) == total, "find_rows matches a key next to NULs and reports them");
        var area = new RangeSelection(null, "A1:E7");
        var compare = tools.Compare(places, stripped, area, area).Result;
        Check(Items(compare).GetArrayLength() == 0 && Page(compare).GetProperty("metadata").GetProperty("left").GetProperty("csv").GetProperty("nulCharacters").GetInt64() == total && !Page(compare).GetProperty("metadata").TryGetProperty("right", out _),
            "compare finds no difference but reports the NULs of the left file");
        foreach (string path in new[] { clean, stripped })
            Check(!Csv(path).TryGetProperty("nulCharacters", out _) && !Page(tools.Read(path, ranges: [new RangeSelection(null, "A1")]).Result).GetProperty("metadata").GetProperty("csv").TryGetProperty("nulCharacters", out _), "a file without NULs has no nulCharacters: " + Path.GetFileName(path));
        Check(!Page(tools.Search(clean, "plain").Result).TryGetProperty("metadata", out _) && !Page(tools.FindRows(clean, ["csv"], "Id", "00123", ["Name"]).Result).TryGetProperty("metadata", out _)
            && !Page(tools.Compare(clean, clean, new RangeSelection(null, "A1"), new RangeSelection(null, "A1")).Result).TryGetProperty("metadata", out _), "search, find_rows and compare of clean files have no metadata");

        // The first NUL far behind the detection sample; index seeks and pages across padded records.
        string Record(int i, string pad) => i == 1 ? "Id|Name|City\n" : $"\"r{i}\"|\"{(i > 20000 ? pad : "")}Name {i}\"|Köln {(i > 20000 && i % 3 == 0 ? pad : "")}{i}\n";
        const int count = 40000;
        string far = Write(files, "nul-far.csv", string.Concat(Enumerable.Range(1, count).Select(i => Record(i, N))));
        long expected = Enumerable.Range(20001, count - 20000).Sum(i => i % 3 == 0 ? 6L : 3L);
        long scans = DelimitedText.Scans;
        info = Items(tools.Inspect(far).Result)[0];
        Check(info.GetProperty("csv").GetProperty("nulCharacters").GetInt64() == expected && info.GetProperty("records").GetInt32() == count && info.GetProperty("csv").GetProperty("delimiter").GetString() == "|", $"NULs that start after {File.ReadAllBytes(far).AsSpan().IndexOf((byte)0)} bytes are read and counted: " + info);
        string?[] Expected(int i) => i == 1 ? ["Id", "Name", "City"] : ["r" + i, "Name " + i, "Köln " + i];
        foreach (var (from, to) in new[] { (1, 3), (19998, 20005), (20479, 20483), (30719, 30723), (39998, 40000) })
        {
            rows = Rows(far, $"A{from}:C{to}");
            Check(rows.GetArrayLength() == to - from + 1 && Enumerable.Range(from, to - from + 1).All(i => rows[i - from].GetProperty("row").GetInt32() == i && Values(rows[i - from]).SequenceEqual(Expected(i))), $"rows {from}..{to} seek correctly past NULs");
        }
        string? next = null;
        int row = 19990;
        do
        {
            var page = Page(tools.Read(far, ranges: [new RangeSelection(null, "A19990:C20509")], pageSize: 100, continuation: next).Result);
            foreach (var item in page.GetProperty("items").EnumerateArray())
            {
                if (item.GetProperty("row").GetInt32() != row || !Values(item).SequenceEqual(Expected(row))) Check(false, "paged row " + row);
                row++;
            }
            next = page.GetProperty("pagination").GetProperty("hasMore").GetBoolean() ? page.GetProperty("pagination").GetProperty("next").GetString() : null;
        } while (next is not null);
        Check(row == 20510 && DelimitedText.Scans == scans + 1, "pages across padded records return every row once, from one scan");
        Check(Items(tools.FindRows(far, ["csv"], "Name", "Name 39999", ["Id"]).Result)[1].GetProperty("row").GetInt32() == 39999, "find_rows matches a padded key far in the file");

        // The windows of the check: a NUL-padded tail of a long file is measured against a full window.
        string line = "abcdefg,hi\n";
        string longText = string.Concat(Enumerable.Repeat(line, 65536 / line.Length + 1));
        Check(Csv(Write(files, "nul-tail.csv", longText + "x," + new string('\0', 60) + "\n")).GetProperty("nulCharacters").GetInt64() == 60, "NULs in a short last window do not refuse a long file");
        string strays = string.Concat(Enumerable.Range(0, 4000).Select(i => i % 100 == 0 ? "ab\u001acd,\0x\n" : line));
        Check(Csv(Write(files, "nul-strays.csv", strays)).GetProperty("nulCharacters").GetInt64() == 40, "a few other control characters next to sparse NULs do not refuse the file");

        // Refused: dense NULs, UTF-16 without a byte order mark in several scripts, binary data; also when they start late.
        Refused(tools.Inspect(Write(files, "nul-dense.csv", string.Concat(Enumerable.Repeat("ab,\0\0\0\n", 100)))).Result, "invalid_document", "NULs in more than a quarter of the text are refused", "NUL", "25%", "utf-16le");
        foreach (var (name, words) in new[] { ("latin", "Name,City\r\nZoë,Köln\r\n"), ("cyrillic", "Город,Улица\r\nМосква,Тверская\r\n"), ("chinese", "城市名称和地址信息,客户的完整姓名\r\n上海市浦东新区世纪大道,张伟明先生\r\n") })
            foreach (bool big in new[] { false, true })
            {
                string bare = Write(files, $"nul-{name}-{(big ? "be" : "le")}.csv", string.Concat(Enumerable.Repeat(words, 50)), new UnicodeEncoding(big, false));
                Refused(tools.Read(bare, ranges: [new RangeSelection(null, "A1")]).Result, "invalid_document", $"UTF-16 {(big ? "BE" : "LE")} without a byte order mark is refused ({name})", "NUL", "utf-16le", "utf-16be");
                Check(!Csv(bare, new CsvOptions { Encoding = big ? "utf-16be" : "utf-16le" }).TryGetProperty("nulCharacters", out _), $"and is read with csv.encoding, without NULs ({name})");
            }
        byte[] random = new byte[200000];
        new Random(7).NextBytes(random);
        string lateBinary = Write(files, "nul-late-binary.csv", [.. Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat(longText, 4))), .. random]);
        foreach (var result in new[] { tools.Inspect(lateBinary).Result, tools.Read(lateBinary, ranges: [new RangeSelection(null, "A1")]).Result, tools.Search(lateBinary, "abc").Result, tools.FindRows(lateBinary, ["csv"], "hi", "hi", ["hi"], headerRow: 1).Result })
            Refused(result, "invalid_document", "binary data after 260 KB of text is refused by every tool", "NUL", "control characters");
        string stored = Path.Combine(files, "nul-stored-zip.csv");
        using (var zip = ZipFile.Open(stored, ZipArchiveMode.Create))
        using (var writer = new StreamWriter(zip.CreateEntry("[Content_Types].xml", CompressionLevel.NoCompression).Open()))
            writer.Write(string.Concat(Enumerable.Repeat("<Default Extension='xml' ContentType='application/xml'/>\n", 3000)));
        Refused(tools.Inspect(stored).Result, "invalid_document", "an uncompressed ZIP package is refused by its signature", "ZIP", "text .csv");
    }

    // One record of the indexed fixture: an Id, then nine short fields. Every 97th record and the
    // records around the first index boundaries quote a field holding the delimiter, a line break
    // and doubled quotes, so index offsets must fall outside quoted fields.
    static string[] IndexedFields(int record)
    {
        if (record == 1) return ["Id", .. Enumerable.Range(1, 9).Select(j => "F" + j)];
        var fields = new string[10];
        fields[0] = "r" + record;
        for (int j = 1; j < 10; j++) fields[j] = ((char)('a' + (record + j) % 26)).ToString() + (record % 10);
        if (record % 97 == 0 || record % 1024 is 0 or 1 or 1023) fields[3] = $"q,{record}\n\"x\"";
        return fields;
    }

    static string Encode(string[] fields) => string.Join(",", fields.Select(f => f.IndexOfAny([',', '"', '\n', '\r']) >= 0 ? "\"" + f.Replace("\"", "\"\"") + "\"" : f));

    // A CSV beyond the former limits (1048576 records, 10000000 fields): scanned once per revision,
    // then range reads seek through the index; checked against the generator, not the product parser.
    static async Task IndexedAsync(string directory)
    {
        string root = Path.Combine(directory, "indexed");
        Directory.CreateDirectory(root);
        var policy = new FilePolicy([root]);
        using var tools = new Tools(policy);
        string path = Path.Combine(root, "indexed.csv");
        const int records = 1_200_000;
        using (var writer = new StreamWriter(path, false, new UTF8Encoding(false), 1 << 20))
            for (int i = 1; i <= records; i++) { writer.Write(Encode(IndexedFields(i))); writer.Write("\r\n"); }
        long bytes = new FileInfo(path).Length;
        Check(bytes < Contract.DefaultMaxSourceBytes, $"the indexed fixture stays under the default source limit ({bytes} bytes)");
        void Expect(string range, int from, int to, string label)
        {
            var rows = Items(tools.Read(path, ranges: [new RangeSelection(null, range)]).Result);
            bool same = rows.GetArrayLength() == to - from + 1 && Enumerable.Range(0, to - from + 1).All(k => rows[k].GetProperty("row").GetInt32() == from + k && Values(rows[k]).SequenceEqual(IndexedFields(from + k)));
            Check(same, $"{label}: rows {from}..{to} equal the generated records");
        }
        long scans = DelimitedText.Scans, hits = CsvScans.Hits;
        var watch = Stopwatch.StartNew();
        var info = Items(tools.Inspect(path).Result)[0];
        long firstMs = watch.ElapsedMilliseconds;
        Check(info.GetProperty("records").GetInt32() == records && info.GetProperty("storedCellArea").GetString() == "A1:J1200000" && info.GetProperty("storedCellCount").GetInt64() == 10L * records && DelimitedText.Scans == scans + 1,
            "inspect counts 1200000 records and 12000000 fields, beyond the former limits, in one scan: " + info);
        watch.Restart();
        Expect("A1199998:J1200000", 1_199_998, 1_200_000, "the last records, from the cache");
        long cachedMs = watch.ElapsedMilliseconds;
        Check(DelimitedText.Scans == scans + 1 && CsvScans.Hits > hits, "the read after inspect reuses the cached scan of this revision");
        Expect("A1:J3", 1, 3, "the first records");
        Expect("A1022:J1027", 1022, 1027, "records across the first index boundary");
        Expect("A600063:J600066", 600_063, 600_066, "records across an index boundary in the middle");
        Expect("A1048575:J1048578", 1_048_575, 1_048_578, "records across the former worksheet row limit");
        Check(DelimitedText.Scans == scans + 1, "range reads never scan again");
        Console.WriteLine($"MEASURE: indexed CSV {records} records x 10 fields, {bytes} bytes; first inspect (hash + full scan) {firstMs} ms; cached tail read (hash + seek) {cachedMs} ms");
        Check(cachedMs < firstMs, $"a cached read is faster than the first scan ({cachedMs} ms < {firstMs} ms)");
        var hits2 = Items(tools.Search(path, "r1199999", match: "exact").Result);
        Check(hits2[0].GetProperty("matchCount").GetInt32() == 1 && hits2[1].GetProperty("address").GetString() == "A1199999" && hits2[1].GetProperty("locator").GetString() == "csv#A1199999", "search reaches a record beyond row 1048576");
        var found = Items(tools.FindRows(path, ["csv"], "Id", "r1150000", ["F1", "F9"]).Result);
        Check(found[0].GetProperty("status").GetString() == "unique_key" && found[1].GetProperty("row").GetInt32() == 1_150_000, "find_rows finds a key beyond row 1048576");
        var diff = Items(tools.Compare(path, path, new RangeSelection(null, "A1199990:J1200000"), new RangeSelection(null, "A1199990:J1200000")).Result);
        Check(diff.GetArrayLength() == 0 && DelimitedText.Scans == scans + 1, "search, find_rows and compare stream the file without scanning it again");
        Refused(tools.Read(path, ranges: [new RangeSelection(null, "A100000001")]).Result, "invalid_input", "a row beyond the CSV record limit is refused", "100000000");
        Check(Items(tools.Read(path, ranges: [new RangeSelection(null, "A1200001:B1200001")]).Result)[0].GetProperty("values").EnumerateArray().All(v => v.ValueKind == JsonValueKind.Null), "a row after the last record reads blank");

        // A changed file is a new revision and is scanned again.
        File.AppendAllText(path, Encode(IndexedFields(records + 1)) + "\r\n");
        Check(Items(tools.Inspect(path).Result)[0].GetProperty("records").GetInt32() == records + 1 && DelimitedText.Scans == scans + 2, "a changed file is scanned again");
        Expect("A1200000:J1200001", 1_200_000, 1_200_001, "the appended record");
        File.Delete(path);

        // Non-ASCII content seeks to true byte offsets in every encoding: multi-byte UTF-8 and
        // surrogate pairs (some split across the parser's 65536-character buffers), UTF-16 and Windows-1252.
        static string[] Wide(int record, bool ascii1252) => record == 1 ? ["Id", "Text", "Note"] : ["n" + record, ascii1252 ? $"Café €{record} ñ" : $"Zoë 😀{record} 日本 €", record % 100 == 0 ? $"multi\nline, \"{record}\"" : "ü"];
        var encodings = new (string Name, Encoding Encoding, bool Bom, bool Ascii1252)[]
        {
            ("utf-8", new UTF8Encoding(false), false, false), ("utf-8-bom", new UTF8Encoding(true), true, false),
            ("utf-16le", new UnicodeEncoding(false, true), true, false), ("utf-16be", new UnicodeEncoding(true, true), true, false),
            ("windows-1252", CodePagesEncodingProvider.Instance.GetEncoding(1252)!, false, true),
        };
        foreach (var (name, encoding, bom, cp) in encodings)
        {
            string file = Path.Combine(root, name + ".csv");
            const int count = 9000;
            string text = string.Concat(Enumerable.Range(1, count).Select(i => Encode(Wide(i, cp)) + "\n"));
            File.WriteAllBytes(file, [.. bom ? encoding.GetPreamble() : [], .. encoding.GetBytes(text)]);
            long before = DelimitedText.Scans;
            var dialect = Items(tools.Inspect(file).Result)[0].GetProperty("csv");
            Check(dialect.GetProperty("encoding").GetString() == (name == "utf-8-bom" ? "utf-8" : name), $"{name}: encoding {dialect}");
            foreach (var (from, to) in new[] { (1023, 1026), (2047, 2050), (4095, 4101), (8190, 8250), (8990, 9000) })
            {
                var rows = Items(tools.Read(file, ranges: [new RangeSelection(null, $"A{from}:C{to}")], maxPageBytes: 220000).Result);
                Check(rows.GetArrayLength() == to - from + 1 && Enumerable.Range(0, to - from + 1).All(k => Values(rows[k]).SequenceEqual(Wide(from + k, cp))), $"{name}: rows {from}..{to} seek correctly");
            }
            Check(DelimitedText.Scans == before + 1, $"{name}: one scan for inspect and every read");
        }

        // Malformed quoting late in the file is refused on the first call with its record number, and not cached.
        string late = Path.Combine(root, "late.csv");
        File.WriteAllText(late, string.Concat(Enumerable.Range(1, 3000).Select(i => i == 2900 ? "\"abc\"def,1\n" : $"v{i},{i}\n")), new UTF8Encoding(false));
        long lateScans = DelimitedText.Scans;
        Refused(tools.Read(late, ranges: [new RangeSelection(null, "A1")]).Result, "invalid_document", "malformed quoting at record 2900 is refused by a read of A1", "record 2900", "closing quote");
        Refused(tools.Read(late, ranges: [new RangeSelection(null, "A1")]).Result, "invalid_document", "and again on the next call (a failed scan is not cached)", "record 2900");
        Check(DelimitedText.Scans == lateScans + 2, "a failed scan is not cached");

        // A cancelled scan is not cached.
        string bomFile = Path.Combine(root, "utf-8-bom.csv");
        CsvScans.Clear();
        using (var lease = new SourceLease(bomFile, null, long.MaxValue))
        {
            long before = DelimitedText.Scans;
            try { _ = new DelimitedText(bomFile, null, new CancellationToken(true)); Check(false, "a cancelled scan throws"); }
            catch (OperationCanceledException) { }
            var reread = new DelimitedText(bomFile, null, default);
            Check(DelimitedText.Scans == before + 2 && !reread.Cached && new DelimitedText(bomFile, null, default).Cached, "a cancelled scan is not cached; the next complete scan is");
        }
        Check(new DelimitedText(bomFile, null, default) is { Cached: false }, "without a held lease nothing is cached or reused");

        // The cache holds at most 8 scans.
        CsvScans.Clear();
        for (int i = 0; i < 11; i++)
            Data(tools.Inspect(Write(root, $"small{i}.csv", $"a,b\n{i},x\n")).Result);
        Check(CsvScans.Count == CsvScans.MaxEntries, $"the scan cache holds at most {CsvScans.MaxEntries} entries ({CsvScans.Count})");
        await Task.CompletedTask;
    }

    // The tools/list surface: csv on the five read tools, read.maxPageBytes without a fixed default.
    static async Task ProtocolAsync(string directory, string files, string semicolon)
    {
        await using var client = await Start(files);
        var list = await client.ListToolsAsync();
        foreach (string name in new[] { "inspect", "read", "search", "find_rows", "compare" })
        {
            var schema = list.Single(t => t.Name == name).ProtocolTool.InputSchema;
            var csv = schema.GetProperty("properties").GetProperty("csv");
            Check(csv.GetRawText().Contains("\"delimiter\"") && csv.GetRawText().Contains("windows-1252"), name + " lists the csv override with its encodings");
        }
        var maxPageBytes = list.Single(t => t.Name == "read").ProtocolTool.InputSchema.GetProperty("properties").GetProperty("maxPageBytes");
        Check(!maxPageBytes.TryGetProperty("default", out var d) || d.ValueKind == JsonValueKind.Null, "read maxPageBytes has no fixed default: " + maxPageBytes);
        int total = list.Sum(t => t.Name.Length + (t.Description?.Length ?? 0) + t.ProtocolTool.InputSchema.GetRawText().Length);
        int read = list.Where(t => Toolsets.Of(t.Name) == Toolsets.Read).Sum(t => t.Name.Length + (t.Description?.Length ?? 0) + t.ProtocolTool.InputSchema.GetRawText().Length);
        Console.WriteLine($"MEASURE: tools/list name+description+inputSchema characters all={total} read={read}");
        Console.WriteLine("MEASURE: csv schema " + list.Single(t => t.Name == "read").ProtocolTool.InputSchema.GetProperty("properties").GetProperty("csv").GetRawText());
        Console.WriteLine("MEASURE: read maxPageBytes schema " + maxPageBytes.GetRawText());
        var call = await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = semicolon, ["ranges"] = new[] { new { range = "A2:B2" } }, ["csv"] = new { delimiter = ";", encoding = "utf-8" } });
        Check(call.IsError != true && call.Content.OfType<TextContentBlock>().First().Text.Contains("Müller, Anna"), "the csv override binds over the protocol");
        var caps = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        string capsText = caps.Content.OfType<TextContentBlock>().First().Text;
        Check(capsText.Contains("\"csvRecords\":100000000") && capsText.Contains("\"csvScannedFields\":2000000000") && capsText.Contains("\"readingSoftPageJsonBytes\":40000"), "capabilities reports the CSV limits and the soft page budget");
        string guide = client.ServerInstructions ?? "";
        Check(guide.Contains(".csv") && guide.Length <= ServerGuide.MaxLength, "the instructions mention CSV within the cap: " + guide.Length);
    }

    static async Task<McpClient> Start(string root)
    {
        var info = Office.StartInfo(["serve", "--root", root]);
        return await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira tabular test", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
    }

    // Non-range reads stop at a soft 40000 bytes, but one larger item still returns whole as
    // long as it fits 220000; an explicit read maxPageBytes on Word is soft the same way.
    static void SoftBudget(Tools tools, string files)
    {
        string many = WordFixture(files, "many.docx", 60, 3000);
        var page = Page(tools.Read(many).Result);
        int bytes = Encoding.UTF8.GetByteCount(page.GetProperty("items").GetRawText());
        Check(page.GetProperty("pagination").GetProperty("hasMore").GetBoolean() && page.GetProperty("pagination").GetProperty("reason").GetString() == "page_byte_limit" && bytes <= PageLimits.SoftPageBytes && bytes > PageLimits.SoftPageBytes - 4000,
            $"Word body pages stop before 40000 bytes ({bytes} bytes, {page.GetProperty("pagination").GetProperty("returned")} blocks)");
        var wide = Page(tools.Read(many, maxPageBytes: 100000).Result);
        int wideBytes = Encoding.UTF8.GetByteCount(wide.GetProperty("items").GetRawText());
        Check(wideBytes > PageLimits.SoftPageBytes && wideBytes <= 100000, $"read maxPageBytes widens a Word page ({wideBytes} bytes)");
        var small = Page(tools.Read(many, maxPageBytes: 2000).Result);
        Check(small.GetProperty("pagination").GetProperty("returned").GetInt32() == 1, "an explicit maxPageBytes below one block is soft: the block still returns");
        string large = WordFixture(files, "large.docx", 2, 50000);
        var big = Page(tools.Read(large).Result);
        Check(big.GetProperty("pagination").GetProperty("returned").GetInt32() == 1 && Encoding.UTF8.GetByteCount(big.GetProperty("items").GetRawText()) > PageLimits.SoftPageBytes, "a single block above 40000 bytes is returned whole");
        var search = Page(tools.Search(many, "lorem", maxMatches: 100).Result);
        Check(Encoding.UTF8.GetByteCount(search.GetProperty("items").GetRawText()) <= PageLimits.SoftPageBytes || search.GetProperty("pagination").GetProperty("returned").GetInt32() == 1, "search pages keep the soft budget");
        Check(Page(tools.Inspect(many).Result).GetProperty("pagination").GetProperty("hasMore").ValueKind == JsonValueKind.False, "small results are unaffected");
        string book = Fixture(files);
        var strict = tools.Read(book, ranges: [new RangeSelection("Data", "A1:D2")], maxPageBytes: 1024, format: "compact").Result;
        Check(Page(strict).GetProperty("pagination").GetProperty("returned").GetInt32() >= 1 && Encoding.UTF8.GetByteCount(Page(strict).GetProperty("items").GetRawText()) <= 1024, "workbook ranges keep their strict maxPageBytes");
    }

    // About one million records x 8 fields: inspect, search and a tail range over the protocol,
    // with the server's peak working set.
    static async Task LargeAsync(string directory)
    {
        string root = Path.Combine(directory, "large");
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "large.csv");
        const int records = 1_000_000;
        using (var writer = new StreamWriter(path, false, new UTF8Encoding(false), 1 << 20))
        {
            writer.Write("Id;Code;Name;Amount;Date;City;Note;Flag\r\n");
            for (int i = 1; i < records; i++)
                writer.Write($"R{i:D7};{i % 9973:D5};\"Name {i}\";{i % 1000},{i % 100:D2};2026-{i % 12 + 1:D2}-{i % 28 + 1:D2};City{i % 50};{(i % 1000 == 0 ? "\"quoted; \"\"note\"\"\"" : "n")};{i % 2}\r\n");
        }
        Console.WriteLine($"MEASURE: large CSV {records} records x 8 fields, {new FileInfo(path).Length} bytes");
        await using var client = await Start(root);
        async Task<(CallToolResult Result, long Ms)> Timed(string tool, Dictionary<string, object?> arguments)
        {
            var watch = Stopwatch.StartNew();
            var result = await client.CallToolAsync(tool, arguments);
            return (result, watch.ElapsedMilliseconds);
        }
        var (inspect, inspectMs) = await Timed("inspect", new() { ["path"] = path });
        var item = Items(inspect)[0];
        Check(item.GetProperty("records").GetInt32() == records && item.GetProperty("storedCellArea").GetString() == "A1:H1000000", "large inspect counts every record: " + item.GetProperty("storedCellArea"));
        var (search, searchMs) = await Timed("search", new() { ["path"] = path, ["query"] = "R0999998" });
        var hits = Items(search);
        Check(hits[0].GetProperty("matchCount").GetInt32() == 1 && hits[1].GetProperty("address").GetString() == "A999999", "large search finds the record near the end");
        var (tail, tailMs) = await Timed("read", new() { ["path"] = path, ["ranges"] = new[] { new { range = "A999996:H1000000" } } });
        var tailRows = Items(tail);
        Check(tailRows.GetArrayLength() == 5 && tailRows[4].GetProperty("values")[0].GetString() == "R0999999", "large tail range reads the last records");
        var (find, findMs) = await Timed("find_rows", new() { ["path"] = path, ["sheets"] = new[] { "csv" }, ["keyHeader"] = "Id", ["key"] = "R0500000", ["columns"] = new[] { "Name", "Note" } });
        Check(Items(find)[0].GetProperty("status").GetString() == "unique_key", "large find_rows finds a unique key");
        var caps = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        long peak = Data(caps).GetProperty("diagnostics").GetProperty("processMemory").GetProperty("peakWorkingSetBytes").GetInt64();
        Console.WriteLine($"MEASURE: large CSV inspect={inspectMs}ms search={searchMs}ms tailRead={tailMs}ms findRows={findMs}ms serverPeakWorkingSet={peak / (1024 * 1024)}MB");
        Check(peak < 1_000_000_000, "large CSV reads keep the server below 1 GB peak working set");
        File.Delete(path);
    }

    static string Fixture(string files)
    {
        string path = Path.Combine(files, "synthetic.xlsx");
        if (!File.Exists(path))
        {
            string temp = Path.Combine(files, "fixture-" + Guid.NewGuid().ToString("N"));
            Folira.Fixture.Create(temp, 10);
            File.Move(Path.Combine(temp, "synthetic.xlsx"), path);
        }
        return path;
    }

    // A minimal Word document with count paragraphs of length characters each.
    static string WordFixture(string files, string name, int count, int length)
    {
        string path = Path.Combine(files, name);
        if (File.Exists(path)) return path;
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        ReadingFixtures.Put(zip, "[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/word/document.xml' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/></Types>");
        ReadingFixtures.Put(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='word/document.xml'/></Relationships>");
        string text = string.Concat(Enumerable.Repeat("lorem ipsum ", length / 12 + 1))[..length];
        ReadingFixtures.Put(zip, "word/document.xml", "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:body>"
            + string.Concat(Enumerable.Range(1, count).Select(i => $"<w:p><w:r><w:t>{i} {text}</w:t></w:r></w:p>")) + "</w:body></w:document>");
        return path;
    }
}
