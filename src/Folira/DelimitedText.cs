using System.Buffers;
using System.Diagnostics;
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
// Sparse NUL characters (padding of some database exports) are dropped: the file is read as if they were
// not there and their number is reported. NULs in the pattern of binary data or UTF-16 are refused (CheckNuls).
// Opening scans the whole file once, so the limits and the quoting check hold for every request,
// however small its range; reads stream the file again and never hold it in memory. The scan of
// a held revision is kept in CsvScans with a sparse index of record byte offsets, so later calls
// on that revision skip the scan and a range read seeks to the indexed record before its first row.
internal sealed class DelimitedText
{
    internal const string SheetName = "csv";
    internal const int MaxColumns = 16384, MaxFieldChars = 64000, IndexInterval = 1024;
    internal const int RecordLimit = 100_000_000;
    internal const long FieldLimit = 2_000_000_000;
    // The scan limits in force; verification lowers them to reach the refusals with small fixtures.
    internal static int MaxRecords = RecordLimit;
    internal static long MaxFields = FieldLimit;
    // Complete validation passes run in this process (verification observes the cache with it).
    internal static long Scans;
    const int SampleChars = 65536, SampleRecords = 200;
    static readonly char[] Candidates = [',', ';', '\t', '|'];

    // What one complete pass learned about one revision; immutable once the pass completed.
    internal sealed class Layout
    {
        public required Encoding Encoding { get; init; }
        public required int Preamble { get; init; }
        public required bool SepLine { get; init; }
        public required char Delimiter { get; init; }
        // How the delimiter and encoding were chosen: detected from the content, given by the file
        // (sep= line, byte order mark), assumed (extension default or fallback) or the csv override.
        public required string DelimiterSource { get; init; }
        public required string EncodingName { get; init; }
        public required string EncodingSource { get; init; }
        public int Records { get; set; }
        public long Cells { get; set; }
        public int MinRow { get; set; }
        public int MaxRow { get; set; }
        public int MinColumn { get; set; } = int.MaxValue;
        public int MaxColumn { get; set; }
        // NUL characters in the whole file, all of them dropped from what is read.
        public long NulCharacters { get; set; }
        // Offsets[k]: byte position of record k * IndexInterval + 1, always outside quoted fields.
        public List<long> Offsets { get; } = [];
    }

    readonly string path;
    readonly Layout layout;
    public char Delimiter => layout.Delimiter;
    public int Records => layout.Records;
    // True when this instance reused a cached scan instead of reading the whole file.
    internal bool Cached { get; }

    internal static bool Is(string path) => Path.GetExtension(path).ToLowerInvariant() is ".csv" or ".tsv";

    public DelimitedText(string path, CsvOptions? options, CancellationToken ct)
    {
        this.path = path;
        options?.Validate();
        string? key = CsvScans.Key(path, options);
        if (key is not null && CsvScans.Get(key) is { } known)
        {
            layout = known;
            Cached = true;
            return;
        }
        layout = Analyze(path, options, ct);
        if (key is not null) CsvScans.Add(key, layout);
    }

    static Layout Analyze(string path, CsvOptions? options, CancellationToken ct)
    {
        var (encoding, encodingName, encodingSource, preamble) = ChooseEncoding(path, options?.Encoding, ct);
        string sample;
        bool complete;
        using (var reader = OpenText(path, encoding, preamble))
        {
            var buffer = new char[SampleChars];
            int read;
            try { read = reader.ReadBlock(buffer, 0, buffer.Length); }
            catch (DecoderFallbackException) { throw NotValid(encodingName, "in its first " + SampleChars + " characters"); }
            // Detection ignores NULs as the parser does; the scan decides whether they are acceptable.
            sample = new string(buffer, 0, read).Replace("\0", "", StringComparison.Ordinal);
            complete = read < buffer.Length;
        }
        char? sep = SepLine(sample);
        if (sep is not null)
        {
            int end = 5;
            if (end < sample.Length && sample[end] == '\r') end++;
            if (end < sample.Length && sample[end] == '\n') end++;
            sample = sample[end..];
        }
        char delimiter;
        string delimiterSource;
        if (options?.DelimiterChar is char given) (delimiter, delimiterSource) = (given, "override");
        else if (sep is char declared) (delimiter, delimiterSource) = (declared, "sepLine");
        else if (Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase)) (delimiter, delimiterSource) = ('\t', "extension");
        else if (Detect(sample, complete) is char found) (delimiter, delimiterSource) = (found, "detected");
        else (delimiter, delimiterSource) = (',', "assumed");
        var layout = new Layout
        {
            Encoding = encoding,
            EncodingName = encodingName,
            EncodingSource = encodingSource,
            Preamble = preamble,
            SepLine = sep is not null,
            Delimiter = delimiter,
            DelimiterSource = delimiterSource,
        };
        Scan(path, layout, ct);
        return layout;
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
        var progress = new ScanProgress();
        try
        {
            using var stream = Open(path);
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
            {
                ct.ThrowIfCancellationRequested();
                progress.Report(() => FormattableString.Invariant($"Checking the encoding of the CSV file: {stream.Position / 1_000_000} of {stream.Length / 1_000_000} MB"));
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

    // Text from a byte position: the end of the byte order mark or a record start, which is
    // always a character boundary. The reader never looks for a byte order mark itself.
    static StreamReader OpenText(string path, Encoding encoding, long position)
    {
        var stream = Open(path);
        stream.Position = position;
        return new StreamReader(stream, encoding, false, 1 << 16);
    }

    // Bytes that chars took in the file: one per char in Windows-1252, two in UTF-16. UTF-8 counts
    // each char of a surrogate pair as two bytes, so that a pair split across two buffers adds up
    // to its four bytes; strict decoding guarantees the text was valid UTF-8.
    static Func<ReadOnlySpan<char>, long> ByteCounter(string encodingName) => encodingName switch
    {
        "utf-16le" or "utf-16be" => chars => 2L * chars.Length,
        "windows-1252" => chars => chars.Length,
        _ => chars =>
        {
            if (chars.IsEmpty) return 0;
            long bytes = Encoding.UTF8.GetByteCount(chars);
            if (char.IsHighSurrogate(chars[^1])) bytes--;
            if (char.IsLowSurrogate(chars[0])) bytes--;
            return bytes;
        }
        ,
    };

    // Coarse progress for long scans, at most once a second (NativeProgress forwards it when the
    // request carried a progress token).
    sealed class ScanProgress
    {
        readonly long started = System.Diagnostics.Stopwatch.GetTimestamp();
        long reported;
        public void Report(Func<string> message)
        {
            long seconds = (long)System.Diagnostics.Stopwatch.GetElapsedTime(started).TotalSeconds;
            if (seconds <= reported) return;
            reported = seconds;
            NativeProgress.Report(message());
        }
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

    // One complete pass: quoting, binary content (CheckNuls) and the limits are checked for the whole file,
    // and the byte offset of every IndexInterval-th record start is kept for seeking.
    static void Scan(string path, Layout layout, CancellationToken ct)
    {
        Interlocked.Increment(ref Scans);
        using var reader = OpenText(path, layout.Encoding, layout.Preamble);
        var parser = new Parser(reader, layout.Delimiter, layout.EncodingName, layout.Preamble, 0, checkNuls: true);
        if (layout.SepLine) parser.SkipLine();
        layout.Offsets.Add(parser.Offset);
        var fields = new List<(int Column, string? Text)>();
        var progress = new ScanProgress();
        long total = 0;
        while (parser.Next(fields, false, null, out int count))
        {
            ct.ThrowIfCancellationRequested();
            int row = parser.Record;
            if (row > MaxRecords)
                throw new FoliraException("scan_limit", FormattableString.Invariant($"The file has more than {MaxRecords} records; no partial result is claimed."), "Split the file into smaller files.");
            total += count;
            if (total > MaxFields)
                throw new FoliraException("scan_limit", FormattableString.Invariant($"The file has more than {MaxFields} fields; no partial result is claimed."), "Split the file into smaller files.");
            foreach (var (column, _) in fields)
            {
                layout.Cells++;
                if (layout.MinRow == 0) layout.MinRow = row;
                layout.MaxRow = row;
                layout.MinColumn = Math.Min(layout.MinColumn, column);
                layout.MaxColumn = Math.Max(layout.MaxColumn, column);
            }
            if (row % IndexInterval == 0)
            {
                layout.Offsets.Add(parser.Offset);
                progress.Report(() => FormattableString.Invariant($"Checking the CSV file: {row:N0} records"));
            }
        }
        layout.Records = parser.Record;
        layout.NulCharacters = parser.NulCharacters;
    }

    public IEnumerable<(int Row, List<StoredCell> Cells)> Rows(int minRow, int maxRow, ISet<int>? selectedColumns, CancellationToken ct)
    {
        // The nearest indexed record at or before minRow; the scan already validated what is skipped.
        int k = Math.Clamp((Math.Max(minRow, 1) - 1) / IndexInterval, 0, layout.Offsets.Count - 1);
        long start = layout.Offsets[k];
        using var reader = OpenText(path, layout.Encoding, start);
        var parser = new Parser(reader, layout.Delimiter, layout.EncodingName, start, k * IndexInterval);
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
                ["delimiterSource"] = layout.DelimiterSource,
                ["encoding"] = layout.EncodingName,
                ["encodingSource"] = layout.EncodingSource,
            };
            if (layout.SepLine) dialect["sepLine"] = true;
            if (layout.NulCharacters > 0) dialect["nulCharacters"] = layout.NulCharacters;
            return dialect;
        }
    }

    // The metadata of results that do not carry the dialect (search, find_rows, compare): the number
    // of dropped NUL characters, or null for a file without any and for every other file type.
    internal static object? NulMetadata(string path, CsvOptions? options, CancellationToken ct)
        => Is(path) && new DelimitedText(path, options, ct).layout.NulCharacters is > 0 and var count ? new { csv = new { nulCharacters = count } } : null;

    public object Inspect() => new Dictionary<string, object?>
    {
        ["sheet"] = SheetName,
        ["state"] = "visible",
        ["locator"] = SheetName,
        ["storedCellArea"] = layout.Cells == 0 ? null : $"{ReadingPackage.Column(layout.MinColumn)}{layout.MinRow}:{ReadingPackage.Column(layout.MaxColumn)}{layout.MaxRow}",
        ["storedCellCount"] = layout.Cells,
        ["records"] = Records,
        ["csv"] = Dialect,
    };

    // RFC 4180 records over a buffered character stream that starts at byte position start, the
    // beginning of record startRecord + 1. Record and field numbers in errors are 1-based; a record
    // may span several lines when a quoted field holds line breaks. Offset is the byte position of
    // the next unread character, so between records it is where the next record starts.
    // NUL characters are skipped wherever they stand, as if the file did not hold them; checkNuls
    // (the complete scan) counts them and refuses the file when they do not look like padding.
    sealed class Parser(TextReader reader, char delimiter, string encodingName, long start, int startRecord, bool checkNuls = false)
    {
        // NULs may be at most one in NulShare characters of a window, other control characters one in ControlShare.
        const int NulShare = 4, ControlShare = 200;
        readonly char[] buffer = new char[1 << 16];
        readonly StringBuilder field = new();
        // A quote opens a quoted section only at the start of a field; inside an unquoted field it is plain text.
        readonly SearchValues<char> stops = SearchValues.Create([delimiter, '\r', '\n', '\0']);
        readonly SearchValues<char> quoteOrNul = SearchValues.Create(['"', '\0']);
        // C0 control characters that text does not use (all but NUL, tab, LF, VT, FF, CR and the delimiter).
        readonly SearchValues<char> controls = SearchValues.Create([.. Enumerable.Range(1, 31).Select(c => (char)c).Where(c => c is not (>= '\t' and <= '\r') && c != delimiter)]);
        readonly Func<ReadOnlySpan<char>, long> bytes = ByteCounter(encodingName);
        int position, length;
        bool firstWindow = true;
        // Bytes of the characters before buffer[0].
        long consumed = start;
        public int Record { get; private set; } = startRecord;
        public long NulCharacters { get; private set; }
        public long Offset => consumed + bytes(buffer.AsSpan(0, position));

        bool Fill()
        {
            if (position < length)
                return true;
            consumed += bytes(buffer.AsSpan(0, length));
            length = 0;
            // ReadBlock fills the buffer except at the end of the file, so CheckNuls always sees the same windows.
            try { length = reader.ReadBlock(buffer, 0, buffer.Length); }
            catch (DecoderFallbackException) { throw NotValid(encodingName, $"near record {Record + 1}"); }
            position = 0;
            if (checkNuls) CheckNuls();
            return length > 0;
        }

        // Text or not, for one window of 65536 characters counted from the start of the text. A window
        // without NULs is never judged. In UTF-16 read as bytes about every second character of
        // Latin text is NUL, and other scripts and binary data mix NULs with other control characters;
        // padding does neither. A shorter last window is measured against a full one, so that a few NULs
        // at the end of a long file weigh no more than elsewhere. A ZIP package (.xlsx) is recognized by
        // its signature too, since its first parts may be stored uncompressed.
        void CheckNuls()
        {
            bool first = firstWindow;
            firstWindow = false;
            var window = buffer.AsSpan(0, length);
            int nuls = window.Count('\0');
            if (nuls == 0) return;
            int size = first ? length : buffer.Length;
            if (first && window.StartsWith("PK\u0003\u0004")) throw Binary("a ZIP package signature");
            if ((long)nuls * NulShare > size) throw Binary($"NUL characters in more than {100 / NulShare}% of the text");
            int others = 0;
            for (int at; (at = window.IndexOfAny(controls)) >= 0; window = window[(at + 1)..])
                if ((long)++others * ControlShare > size) throw Binary("NUL characters among other control characters");
            NulCharacters += nuls;
        }

        void SkipNuls()
        {
            int next = buffer.AsSpan(position, length - position).IndexOfAnyExcept('\0');
            position = next < 0 ? length : position + next;
        }

        // The next character that is not NUL.
        int Peek()
        {
            while (Fill())
            {
                if (buffer[position] != '\0') return buffer[position];
                SkipNuls();
            }
            return -1;
        }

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

        FoliraException Binary(string found) => new("invalid_document",
            $"The file contains {found} near record {Record + 1}, so it is binary data or UTF-16 text without a byte order mark, not text with a few NUL characters as padding; it is not read as CSV.",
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
                        if (buffer[position] == '\0') { SkipNuls(); continue; }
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
                        if (c == '\0') { SkipNuls(); continue; }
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

// The complete scans of recently read CSV/TSV revisions. A scan is cached only for a file read
// through a held SourceLease, keyed by the original path, its SHA256 revision (hashed on every
// call) and the csv override, so a cached scan never describes another revision. At most 8
// entries; an entry unused for 10 minutes, an older revision of the same file and everything at
// server shutdown are dropped. A scan that failed or was cancelled is never stored.
internal static class CsvScans
{
    internal const int MaxEntries = 8;
    internal static readonly TimeSpan Idle = TimeSpan.FromMinutes(10);
    sealed class Entry(string path, DelimitedText.Layout layout)
    {
        public string Path { get; } = path;
        public DelimitedText.Layout Layout { get; } = layout;
        public long Used = Stopwatch.GetTimestamp();
    }
    static readonly object gate = new();
    static readonly Dictionary<string, Entry> entries = new(StringComparer.Ordinal);
    static Timer? timer;
    // Calls served from the cache (verification).
    internal static long Hits;

    internal static int Count { get { lock (gate) return entries.Count; } }

    // null when the file is not read through a held lease (no revision to bind the scan to).
    internal static string? Key(string contentPath, CsvOptions? options)
    {
        if (SourceLease.Held(contentPath) is not { } source) return null;
        return source.Path.ToUpperInvariant() + "|" + source.Revision + "|" + (options?.DelimiterChar is char d ? ((int)d).ToString(System.Globalization.CultureInfo.InvariantCulture) : "") + "|" + options?.Encoding;
    }

    internal static DelimitedText.Layout? Get(string key)
    {
        lock (gate)
        {
            Expire();
            if (!entries.TryGetValue(key, out var entry)) return null;
            entry.Used = Stopwatch.GetTimestamp();
            Interlocked.Increment(ref Hits);
            return entry.Layout;
        }
    }

    internal static void Add(string key, DelimitedText.Layout layout)
    {
        string path = key[..key.IndexOf('|')], revision = key.Split('|')[1];
        lock (gate)
        {
            Expire();
            foreach (var old in entries.Where(e => e.Value.Path == path && !e.Key.StartsWith(path + "|" + revision + "|", StringComparison.Ordinal)).Select(e => e.Key).ToArray())
                entries.Remove(old);
            entries[key] = new Entry(path, layout);
            while (entries.Count > MaxEntries)
                entries.Remove(entries.MinBy(e => e.Value.Used).Key);
            timer ??= new Timer(_ => { lock (gate) Expire(); }, null, 60_000, 60_000);
        }
    }

    static void Expire()
    {
        foreach (var key in entries.Where(e => Stopwatch.GetElapsedTime(e.Value.Used) >= Idle).Select(e => e.Key).ToArray())
            entries.Remove(key);
    }

    internal static void Clear() { lock (gate) entries.Clear(); }
}
