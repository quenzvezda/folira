using System.Buffers;
using System.Text;
using System.Text.Json.Serialization;

namespace Folira;

// Optional override of what Folira detects in a .csv/.tsv file.
public sealed record CsvOptions
{
    [JsonPropertyName("delimiter")] public string? Delimiter { get; init; }
    [JsonPropertyName("encoding"), CsvEncodings] public string? Encoding { get; init; }

    internal char? DelimiterChar => Delimiter switch
    {
        null => null,
        "tab" or "\\t" => '\t',
        { Length: 1 } d when d[0] is not ('"' or '\r' or '\n' or '\0') => d[0],
        _ => throw new InputException("csv.delimiter must be one character other than a quote or a line break, such as , ; | or a tab (\"\\t\" or \"tab\")."),
    };

    internal void Validate()
    {
        _ = DelimiterChar;
        if (Encoding is not null)
            TextMatch.Validate(Encoding, AllowedValueSets.Values(new CsvEncodingsAttribute()), "csv.encoding");
    }
}

// A .csv or .tsv file read as one worksheet named "csv": record n is row n, field k is column
// k, and every non-empty field is text exactly as stored (no number, date or type inference).
// Quoting follows RFC 4180 with one leniency: a quote opens a quoted section only at the start of a
// field, so a quote inside an unquoted field (5" pipe) is literal text returned as stored. Ambiguous
// quoting (text after a closing quote, a quote left open) is refused with its record number, never repaired.
// Opening scans the whole file once, so the limits and the quoting check hold for every request,
// however small its range; reads stream the file again and never hold it in memory.
internal sealed class DelimitedText
{
    internal const string SheetName = "csv";
    internal const int MaxRecords = 1_048_576, MaxFields = 10_000_000, MaxColumns = 16384, MaxFieldChars = 64000;
    const int SampleChars = 65536, SampleRecords = 200;
    static readonly char[] Candidates = [',', ';', '\t', '|'];

    readonly string path;
    readonly Encoding encoding;
    readonly int preamble;
    readonly bool sepLine;
    public char Delimiter { get; }
    public int Records { get; private set; }
    int cells, minRow, maxRow, minColumn = int.MaxValue, maxColumn;
    // How the delimiter and encoding were chosen: detected from the content, given by the file
    // (sep= line, byte order mark), assumed (extension default or fallback) or the csv override.
    readonly string delimiterSource, encodingName, encodingSource;

    internal static bool Is(string path) => Path.GetExtension(path).ToLowerInvariant() is ".csv" or ".tsv";

    public DelimitedText(string path, CsvOptions? options, CancellationToken ct)
    {
        this.path = path;
        options?.Validate();
        (encoding, encodingName, encodingSource, preamble) = ChooseEncoding(path, options?.Encoding, ct);
        string sample;
        bool complete;
        using (var reader = OpenText())
        {
            var buffer = new char[SampleChars];
            int read;
            try { read = reader.ReadBlock(buffer, 0, buffer.Length); }
            catch (DecoderFallbackException) { throw NotValid(encodingName, "in its first " + SampleChars + " characters"); }
            sample = new string(buffer, 0, read);
            complete = read < buffer.Length;
        }
        char? sep = SepLine(sample);
        if (sep is not null)
        {
            sepLine = true;
            int end = 5;
            if (end < sample.Length && sample[end] == '\r') end++;
            if (end < sample.Length && sample[end] == '\n') end++;
            sample = sample[end..];
        }
        if (options?.DelimiterChar is char given) (Delimiter, delimiterSource) = (given, "override");
        else if (sep is char declared) (Delimiter, delimiterSource) = (declared, "sepLine");
        else if (Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase)) (Delimiter, delimiterSource) = ('\t', "extension");
        else if (Detect(sample, complete) is char found) (Delimiter, delimiterSource) = (found, "detected");
        else (Delimiter, delimiterSource) = (',', "assumed");
        Scan(ct);
    }

    static (Encoding, string, string, int) ChooseEncoding(string path, string? requested, CancellationToken ct)
    {
        Span<byte> head = stackalloc byte[4];
        int length;
        using (var stream = Open(path))
            length = stream.ReadAtLeast(head, 4, throwOnEndOfStream: false);
        head = head[..length];
        string? bom = head.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]) ? "utf-8"
            : head.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE]) ? "utf-16le"
            : head.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF]) ? "utf-16be" : null;
        int bomLength = bom == "utf-8" ? 3 : bom is null ? 0 : 2;
        if (requested is not null)
        {
            if (bom is not null && bom != requested)
                throw new FoliraException("invalid_document", $"The file starts with a {bom} byte order mark, which conflicts with csv.encoding {requested}.", "Omit csv.encoding to use the byte order mark, or pass csv.encoding " + bom + ".");
            return (EncodingOf(requested), requested, "override", bomLength);
        }
        if (bom is not null)
            return (EncodingOf(bom), bom, "bom", bomLength);
        // No byte order mark: strict UTF-8 when the whole file decodes as UTF-8, else Windows-1252.
        var decoder = new UTF8Encoding(false, true).GetDecoder();
        byte[] buffer = ArrayPool<byte>.Shared.Rent(1 << 20);
        try
        {
            using var stream = Open(path);
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
            {
                ct.ThrowIfCancellationRequested();
                decoder.GetCharCount(buffer, 0, read, false);
            }
            decoder.GetCharCount(buffer, 0, 0, true);
            return (EncodingOf("utf-8"), "utf-8", "detected", 0);
        }
        catch (DecoderFallbackException)
        {
            return (EncodingOf("windows-1252"), "windows-1252", "assumed", 0);
        }
        finally { ArrayPool<byte>.Shared.Return(buffer); }
    }

    static FoliraException NotValid(string encoding, string where) => new("invalid_document", $"The file is not valid {encoding} text {where}.",
        "Pass the right csv.encoding (utf-8, utf-16le, utf-16be or windows-1252), or omit it to detect the encoding.");

    static Encoding EncodingOf(string name) => name switch
    {
        "utf-8" => new UTF8Encoding(false, true),
        "utf-16le" => new UnicodeEncoding(false, false, true),
        "utf-16be" => new UnicodeEncoding(true, false, true),
        _ => CodePagesEncodingProvider.Instance.GetEncoding(1252)!,
    };

    static FileStream Open(string path) => new(path, FileMode.Open, FileAccess.Read, FileShare.Read, 1 << 16, FileOptions.SequentialScan);

    StreamReader OpenText()
    {
        var stream = Open(path);
        stream.Position = preamble;
        return new StreamReader(stream, encoding, false, 1 << 16);
    }

    // Excel's "sep=;" first line names the delimiter and is not a record.
    static char? SepLine(string sample)
    {
        if (sample.Length < 5 || !sample.StartsWith("sep=", StringComparison.OrdinalIgnoreCase) || sample[4] is '"' or '\r' or '\n' or '\0')
            return null;
        return sample.Length == 5 || sample[5] is '\r' or '\n' ? sample[4] : null;
    }

    // The candidate that splits the most sampled records into its most common field count
    // (at least two fields); quoted delimiters do not count. Ties prefer more fields, then
    // the order , ; tab |. None qualifies for a single-column file.
    static char? Detect(string sample, bool complete)
    {
        char? best = null;
        (int Score, int Fields) top = (0, 0);
        foreach (char candidate in Candidates)
        {
            var counts = FieldCounts(sample, candidate, complete);
            if (counts.Count == 0)
                continue;
            var modal = counts.GroupBy(c => c).OrderByDescending(g => g.Count()).ThenByDescending(g => g.Key).First();
            if (modal.Key < 2)
                continue;
            if (modal.Count() > top.Score || modal.Count() == top.Score && modal.Key > top.Fields)
            {
                top = (modal.Count(), modal.Key);
                best = candidate;
            }
        }
        return best;
    }

    static List<int> FieldCounts(string sample, char delimiter, bool complete)
    {
        var counts = new List<int>();
        int fields = 1;
        bool quoted = false, fieldStart = true, pending = false;
        for (int i = 0; i < sample.Length && counts.Count < SampleRecords; i++)
        {
            char c = sample[i];
            pending = true;
            if (quoted)
            {
                if (c == '"')
                {
                    if (i + 1 < sample.Length && sample[i + 1] == '"') i++;
                    else quoted = false;
                }
                continue;
            }
            if (c == '"' && fieldStart) { quoted = true; fieldStart = false; }
            else if (c == delimiter) { fields++; fieldStart = true; }
            else if (c is '\r' or '\n')
            {
                if (c == '\r' && i + 1 < sample.Length && sample[i + 1] == '\n') i++;
                counts.Add(fields);
                fields = 1;
                fieldStart = true;
                pending = false;
            }
            else fieldStart = false;
        }
        // The last record counts only when the sample holds the whole file.
        if (complete && pending && !quoted && counts.Count < SampleRecords)
            counts.Add(fields);
        return counts;
    }

    // One complete pass: quoting, binary content and the limits are checked for the whole file.
    void Scan(CancellationToken ct)
    {
        using var reader = OpenText();
        var parser = new Parser(reader, Delimiter, encodingName);
        if (sepLine) parser.SkipLine();
        var fields = new List<(int Column, string? Text)>();
        long total = 0;
        while (parser.Next(fields, false, null, out int count))
        {
            ct.ThrowIfCancellationRequested();
            int row = parser.Record;
            if (row > MaxRecords)
                throw new FoliraException("scan_limit", $"The file has more than {MaxRecords} records, the worksheet row limit; no partial result is claimed.", "Split the file into smaller files.");
            total += count;
            if (total > MaxFields)
                throw new FoliraException("scan_limit", $"The file has more than {MaxFields} fields; no partial result is claimed.", "Split the file into smaller files.");
            foreach (var (column, _) in fields)
            {
                cells++;
                if (minRow == 0) minRow = row;
                maxRow = row;
                minColumn = Math.Min(minColumn, column);
                maxColumn = Math.Max(maxColumn, column);
            }
        }
        Records = parser.Record;
    }

    public IEnumerable<(int Row, List<StoredCell> Cells)> Rows(int minRow, int maxRow, ISet<int>? selectedColumns, CancellationToken ct)
    {
        using var reader = OpenText();
        var parser = new Parser(reader, Delimiter, encodingName);
        if (sepLine) parser.SkipLine();
        var fields = new List<(int Column, string? Text)>();
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            int row = parser.Record + 1;
            if (row > maxRow)
                yield break;
            bool keep = row >= minRow;
            if (!parser.Next(fields, keep, selectedColumns, out _))
                yield break;
            if (!keep)
                continue;
            var cells = new List<StoredCell>(fields.Count);
            foreach (var (column, text) in fields)
                if (text is not null)
                    cells.Add(new(ReadingPackage.Column(column) + row, text, text, "string", null, null, null, null, "stored text", null, null, null));
            yield return (row, cells);
        }
    }

    // What inspect and read report: the dialect and how each part of it was chosen.
    public object Dialect
    {
        get
        {
            var dialect = new Dictionary<string, object?>
            {
                ["delimiter"] = Delimiter == '\t' ? "\t" : Delimiter.ToString(),
                ["delimiterSource"] = delimiterSource,
                ["encoding"] = encodingName,
                ["encodingSource"] = encodingSource,
            };
            if (sepLine) dialect["sepLine"] = true;
            return dialect;
        }
    }

    public object Inspect() => new Dictionary<string, object?>
    {
        ["sheet"] = SheetName,
        ["state"] = "visible",
        ["locator"] = SheetName,
        ["storedCellArea"] = cells == 0 ? null : $"{ReadingPackage.Column(minColumn)}{minRow}:{ReadingPackage.Column(maxColumn)}{maxRow}",
        ["storedCellCount"] = cells,
        ["records"] = Records,
        ["csv"] = Dialect,
    };

    // RFC 4180 records over a buffered character stream. Record and field numbers in errors are
    // 1-based; a record may span several lines when a quoted field holds line breaks.
    sealed class Parser(TextReader reader, char delimiter, string encodingName)
    {
        readonly char[] buffer = new char[1 << 16];
        readonly StringBuilder field = new();
        // A quote opens a quoted section only at the start of a field; inside an unquoted field it is plain text.
        readonly SearchValues<char> stops = SearchValues.Create([delimiter, '\r', '\n', '\0']);
        readonly SearchValues<char> quoteOrNul = SearchValues.Create(['"', '\0']);
        int position, length;
        public int Record { get; private set; }

        bool Fill()
        {
            if (position < length)
                return true;
            try { length = reader.Read(buffer, 0, buffer.Length); }
            catch (DecoderFallbackException) { throw NotValid(encodingName, $"near record {Record + 1}"); }
            position = 0;
            return length > 0;
        }

        int Peek() => Fill() ? buffer[position] : -1;

        void EndOfLine()
        {
            int c = Peek();
            if (c == '\r')
            {
                position++;
                if (Peek() == '\n') position++;
            }
            else if (c == '\n')
                position++;
        }

        public void SkipLine()
        {
            while (Peek() is int c && c >= 0 && c is not ('\r' or '\n'))
                position++;
            EndOfLine();
        }

        FoliraException Malformed(int column, string problem) => new("invalid_document",
            $"CSV quoting is malformed in record {Record + 1}, field {column}: {problem}. Nothing was repaired.",
            "Fix the quoting in the file: quote the whole field and double each quote inside it. If the delimiter was detected wrongly, pass csv.delimiter.");

        static FoliraException Binary() => new("invalid_document",
            "The file contains NUL characters, so it is binary data or UTF-16 text without a byte order mark; it is not read as CSV.",
            "Use a text .csv/.tsv file; for UTF-16 without a byte order mark pass csv.encoding utf-16le or utf-16be.");

        static FoliraException TooLong() => new("item_limit", $"A field exceeds {MaxFieldChars} characters; it has not been silently shortened.", "Use a file with shorter fields.");

        // Reads one record into fields: (column, text) for every non-empty field, the text only
        // when materialize is set and the column is selected. count is the number of fields.
        public bool Next(List<(int Column, string? Text)> fields, bool materialize, ISet<int>? selected, out int count)
        {
            fields.Clear();
            count = 0;
            if (Peek() < 0)
                return false;
            int column = 0;
            while (true)
            {
                column++;
                if (column > MaxColumns)
                    throw new FoliraException("scan_limit", $"Record {Record + 1} has more than {MaxColumns} fields, the worksheet column limit (A..XFD).", "Use a file with fewer columns, or pass csv.delimiter if the delimiter was detected wrongly.");
                bool keep = materialize && (selected is null || selected.Contains(column));
                field.Clear();
                int size = 0;
                bool endOfRecord;
                if (Peek() == '"')
                {
                    position++;
                    while (true)
                    {
                        if (!Fill())
                            throw Malformed(column, "a quoted field is not closed before the end of the file");
                        var span = buffer.AsSpan(position, length - position);
                        int stop = span.IndexOfAny(quoteOrNul);
                        var chunk = stop < 0 ? span : span[..stop];
                        size += chunk.Length;
                        if (size > MaxFieldChars) throw TooLong();
                        if (keep) field.Append(chunk);
                        if (stop < 0) { position = length; continue; }
                        position += stop;
                        if (buffer[position] == '\0') throw Binary();
                        position++;
                        if (Peek() == '"')
                        {
                            position++;
                            if (++size > MaxFieldChars) throw TooLong();
                            if (keep) field.Append('"');
                            continue;
                        }
                        break;
                    }
                    int after = Peek();
                    if (after == delimiter) { position++; endOfRecord = false; }
                    else if (after is < 0 or '\r' or '\n') { EndOfLine(); endOfRecord = true; }
                    else throw Malformed(column, "text follows the closing quote of a quoted field");
                }
                else
                {
                    while (true)
                    {
                        if (!Fill()) { endOfRecord = true; break; }
                        var span = buffer.AsSpan(position, length - position);
                        int stop = span.IndexOfAny(stops);
                        var chunk = stop < 0 ? span : span[..stop];
                        size += chunk.Length;
                        if (size > MaxFieldChars) throw TooLong();
                        if (keep) field.Append(chunk);
                        if (stop < 0) { position = length; continue; }
                        position += stop;
                        char c = buffer[position];
                        if (c == '\0') throw Binary();
                        if (c == delimiter) { position++; endOfRecord = false; }
                        else { EndOfLine(); endOfRecord = true; }
                        break;
                    }
                }
                if (size > 0)
                    fields.Add((column, keep ? field.ToString() : null));
                if (endOfRecord)
                {
                    count = column;
                    Record++;
                    return true;
                }
            }
        }
    }
}
