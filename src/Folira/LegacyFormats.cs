using System.Buffers.Binary;
using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace Folira;

// Checks a private copy of a legacy .xls, .xlsb or .doc file before it may reach Office. The
// signature must match the extension (an .xls/.doc file is a compound file, an .xlsx-family
// .xlsb a ZIP package), so HTML or text saved under an .xls name never reaches Excel, which
// would fetch the resources it references. Encryption that Office could only open with a
// password is refused here when the container shows it.
internal static class LegacyContainer
{
    internal static readonly byte[] CompoundSignature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

    // Macros: VBA or Excel 4 macro sheets are present (never read or run). FilePass: the .xls
    // workbook stream is encrypted; Excel opens it only with Excel's default password, so a
    // failed open is then reported as password protection.
    internal sealed record Facts(bool Macros, bool FilePass);

    public static Facts Check(string path, string extension)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        Span<byte> header = stackalloc byte[8];
        int read = stream.ReadAtLeast(header, 8, throwOnEndOfStream: false);
        bool compound = read == 8 && header.SequenceEqual(CompoundSignature);
        bool zip = read >= 4 && header[0] == 0x50 && header[1] == 0x4b && header[2] == 0x03 && header[3] == 0x04;
        if (extension == ".xlsb")
        {
            if (compound)
            {
                var encrypted = new CompoundFile(stream);
                if (encrypted.RootChild("EncryptionInfo") is not null || encrypted.RootChild("EncryptedPackage") is not null) throw Protected(extension);
                throw new FoliraException("unsupported_format", "This .xlsb file is a compound file, not an Excel Binary Workbook package.", "Open it in the program that created it and save it as an Excel Workbook (.xlsx), then read that copy.");
            }
            if (!zip) throw NotBinary(extension);
            stream.Dispose();
            using var package = ReadingPackage.Open(path);
            if (package.GetEntry("xl/workbook.bin") is null)
                throw new FoliraException("unsupported_format", "This .xlsb file is a ZIP package without an Excel binary workbook part; it is probably an .xlsx or .xlsm file with an .xlsb name.", "Rename it to .xlsx (or .xlsm if it has macros) and read it directly.");
            return new(package.Entries.Any(e => e.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase) || e.FullName.StartsWith("xl/macrosheets/", StringComparison.OrdinalIgnoreCase)), false);
        }
        if (zip)
        {
            string modern = extension == ".doc" ? ".docx (or .docm if it has macros)" : ".xlsx (or .xlsm if it has macros)";
            throw new FoliraException("unsupported_format", $"This {extension} file is an OpenXML package with a {extension} name.", $"Rename it to {modern} and read it directly.");
        }
        if (!compound) throw NotBinary(extension);
        var file = new CompoundFile(stream);
        if (file.RootChild("EncryptionInfo") is not null || file.RootChild("EncryptedPackage") is not null) throw Protected(extension);
        if (extension == ".doc")
        {
            var body = file.RootChild("WordDocument") ?? throw NoStream(extension, "a Word document stream");
            byte[] fib = file.Read(body, 12);
            if (fib.Length < 12 || BinaryPrimitives.ReadUInt16LittleEndian(fib) is not (0xa5ec or 0xa5dc)) throw NoStream(extension, "a Word 6.0 or later document");
            // FibBase.fEncrypted: the document is encrypted or obfuscated with a password.
            if ((BinaryPrimitives.ReadUInt16LittleEndian(fib.AsSpan(10)) & 0x0100) != 0) throw Protected(extension);
            return new(file.RootChild("Macros") is not null, false);
        }
        var workbook = file.RootChild("Workbook") ?? file.RootChild("Book") ?? throw NoStream(extension, "an Excel workbook stream");
        bool macros = file.RootChild("_VBA_PROJECT_CUR") is not null, filePass = false;
        // BIFF records of the workbook globals, up to their EOF record: FILEPASS marks an
        // encrypted stream; BOUNDSHEET types 1 and 6 are Excel 4 macro sheets and VB modules.
        byte[] globals = file.Read(workbook, 1 << 20);
        if (globals.Length < 4 || BinaryPrimitives.ReadUInt16LittleEndian(globals) != 0x0809) throw NoStream(extension, "a BIFF5 or BIFF8 workbook");
        for (int at = 0; at + 4 <= globals.Length;)
        {
            int type = BinaryPrimitives.ReadUInt16LittleEndian(globals.AsSpan(at)), length = BinaryPrimitives.ReadUInt16LittleEndian(globals.AsSpan(at + 2));
            if (type == 0x000a) break;
            if (type == 0x002f) filePass = true;
            // After FILEPASS the record contents are encrypted; only the headers stay readable.
            if (type == 0x0085 && !filePass && length >= 6 && at + 9 < globals.Length && globals[at + 9] is 1 or 6) macros = true;
            at += 4 + length;
        }
        return new(macros, filePass);
    }

    // VBA in an OpenXML package (.xlsm/.docm) or Excel 4 macro sheets; never read or run.
    public static bool PackageMacros(string path)
    {
        using var package = ReadingPackage.Open(path);
        return package.Entries.Any(e => e.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase) || e.FullName.StartsWith("xl/macrosheets/", StringComparison.OrdinalIgnoreCase));
    }

    internal static FoliraException Protected(string extension) => new("password_protected",
        $"This {extension} file is password-protected (encrypted). Folira never asks for, stores or tries passwords.",
        $"Open it in {(extension == ".doc" ? "Word" : "Excel")} with its password and save an unencrypted {(extension == ".doc" ? ".docx" : ".xlsx")} copy, then read that copy.");

    static FoliraException NotBinary(string extension) => NotReadable(extension, ContentKind.Text);

    // Content that no read route handles: text that is not HTML (XML Spreadsheet 2003, RTF, MHT,
    // CSV or plain text), other binary content, or a container under an .htm/.html name.
    internal static FoliraException NotReadable(string extension, ContentKind kind)
    {
        if (extension is ".htm" or ".html")
            return new("unsupported_format", $"This {extension} file is not HTML text but {(kind == ContentKind.Compound ? "a compound file" : kind == ContentKind.Zip ? "a ZIP package" : "binary content")}.",
                "Rename it to its real type (.xls, .doc, .xlsx or .docx) and read it, or open it in the program that created it.");
        string binary = extension == ".doc" ? "a Word 97-2003 binary document" : extension == ".xlsb" ? "an Excel Binary Workbook" : "an Excel 97-2003 binary workbook";
        return new("unsupported_format",
            kind == ContentKind.Binary
                ? $"This {extension} file is neither {binary} nor HTML nor an OpenXML package; Folira does not read it."
                : $"This {extension} file is neither {binary} nor HTML: it is probably XML (such as XML Spreadsheet 2003), RTF, MHT or plain text saved with a {extension} name. Folira does not open such files in Office, which would fetch the external resources they reference.",
            extension == ".doc"
                ? "Open it in Word yourself and save it as a Word Document (.docx), then read that copy."
                : "If it is a table exported as XML or text, open it in Excel yourself and save it as an Excel Workbook (.xlsx) or as .csv, then read that copy.");
    }

    static FoliraException NoStream(string extension, string what) => new("unsupported_format",
        $"This {extension} file is a compound file without {what}; it is not a file Folira converts.",
        $"Open it in the program that created it and save it as {(extension == ".doc" ? ".docx" : ".xlsx")}, then read that copy.");

    // A bounded reader of the Compound File Binary format ([MS-CFB]): the header, the FAT and
    // mini FAT, the directory and the first bytes of a stream. Every sector number and chain
    // length is checked against the file size, so a damaged file fails instead of looping.
    internal sealed class CompoundFile
    {
        internal sealed record Entry(string Name, byte Type, uint Left, uint Right, uint Child, uint Start, long Size);
        const uint EndOfChain = 0xfffffffe;
        const int MaxEntries = 65_536;
        readonly Stream stream;
        readonly int sectorSize;
        readonly long sectorCount;
        readonly uint[] fat;
        readonly uint[] miniFat;
        readonly uint cutoff;
        readonly List<Entry> entries = [];

        static FoliraException Damaged() => new("invalid_document", "The compound file structure is damaged or outside the supported bounds.", "Open the file in Office to check it, or use another copy.");
        static uint U32(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadUInt32LittleEndian(b[at..]);
        static ushort U16(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadUInt16LittleEndian(b[at..]);

        public CompoundFile(Stream stream)
        {
            this.stream = stream;
            byte[] h = new byte[512];
            stream.Position = 0;
            if (stream.ReadAtLeast(h, 512, throwOnEndOfStream: false) != 512) throw Damaged();
            ushort major = U16(h, 0x1a), shift = U16(h, 0x1e);
            if (U16(h, 0x1c) != 0xfffe || !(major == 3 && shift == 9 || major == 4 && shift == 12) || U16(h, 0x20) != 6) throw Damaged();
            sectorSize = 1 << shift;
            sectorCount = (stream.Length - sectorSize + sectorSize - 1) / sectorSize;
            if (sectorCount <= 0) throw Damaged();
            cutoff = U32(h, 0x38);
            uint fatSectors = U32(h, 0x2c);
            if (fatSectors == 0 || fatSectors > sectorCount) throw Damaged();
            var fatList = new List<uint>();
            for (int i = 0; i < 109 && fatList.Count < fatSectors; i++) fatList.Add(U32(h, 0x4c + 4 * i));
            uint difat = U32(h, 0x44);
            for (long guard = 0; fatList.Count < fatSectors; guard++)
            {
                if (guard >= sectorCount) throw Damaged();
                byte[] d = Sector(difat);
                for (int i = 0; i < sectorSize / 4 - 1 && fatList.Count < fatSectors; i++) fatList.Add(U32(d, 4 * i));
                difat = U32(d, sectorSize - 4);
            }
            fat = new uint[fatList.Count * (sectorSize / 4)];
            for (int i = 0; i < fatList.Count; i++)
            {
                byte[] s = Sector(fatList[i]);
                for (int j = 0; j < sectorSize / 4; j++) fat[i * (sectorSize / 4) + j] = U32(s, 4 * j);
            }
            foreach (uint id in Chain(U32(h, 0x30), fat))
            {
                byte[] s = Sector(id);
                for (int at = 0; at < sectorSize; at += 128)
                {
                    if (entries.Count >= MaxEntries) throw Damaged();
                    int length = Math.Min((int)U16(s, at + 0x40), 64);
                    string name = length >= 2 ? Encoding.Unicode.GetString(s, at, length - 2) : "";
                    long size = major == 3 ? U32(s, at + 0x78) : BinaryPrimitives.ReadInt64LittleEndian(s.AsSpan(at + 0x78));
                    entries.Add(new(name, s[at + 0x42], U32(s, at + 0x44), U32(s, at + 0x48), U32(s, at + 0x4c), U32(s, at + 0x74), size));
                }
            }
            if (entries.Count == 0 || entries[0].Type != 5) throw Damaged();
            var mini = new List<uint>();
            if (U32(h, 0x40) > 0)
                foreach (uint id in Chain(U32(h, 0x3c), fat))
                {
                    byte[] s = Sector(id);
                    for (int j = 0; j < sectorSize / 4; j++) mini.Add(U32(s, 4 * j));
                }
            miniFat = [.. mini];
        }

        byte[] Sector(uint id)
        {
            if (id >= sectorCount) throw Damaged();
            byte[] buffer = new byte[sectorSize];
            stream.Position = (long)(id + 1) * sectorSize;
            int read = stream.ReadAtLeast(buffer, sectorSize, throwOnEndOfStream: false);
            if (read == 0) throw Damaged();
            return buffer;
        }

        IEnumerable<uint> Chain(uint start, uint[] table)
        {
            uint id = start;
            for (long steps = 0; id != EndOfChain; steps++)
            {
                if (id >= table.Length || steps >= table.Length) throw Damaged();
                yield return id;
                id = table[id];
            }
        }

        // A direct child of the root storage, by name (case-insensitive, as in CFB).
        public Entry? RootChild(string name)
        {
            var pending = new Stack<uint>();
            var seen = new HashSet<uint>();
            pending.Push(entries[0].Child);
            while (pending.Count > 0)
            {
                uint id = pending.Pop();
                if (id >= entries.Count || !seen.Add(id)) continue;
                var entry = entries[(int)id];
                if (entry.Name.Equals(name, StringComparison.OrdinalIgnoreCase) && entry.Type is 1 or 2) return entry;
                pending.Push(entry.Left);
                pending.Push(entry.Right);
            }
            return null;
        }

        // The first max bytes of a stream.
        public byte[] Read(Entry entry, int max)
        {
            int size = (int)Math.Min(Math.Max(entry.Size, 0), max);
            var result = new byte[size];
            int filled = 0;
            if (entry.Size < cutoff)
            {
                // Small streams live in 64-byte mini sectors inside the root entry's chain.
                var container = Chain(entries[0].Start, fat).ToList();
                foreach (uint mini in Chain(entry.Start, miniFat))
                {
                    if (filled >= size) break;
                    long offset = (long)mini * 64;
                    int index = (int)(offset / sectorSize);
                    if (index >= container.Count) throw Damaged();
                    byte[] s = Sector(container[index]);
                    int count = Math.Min(64, size - filled);
                    Array.Copy(s, (int)(offset % sectorSize), result, filled, count);
                    filled += count;
                }
            }
            else
                foreach (uint id in Chain(entry.Start, fat))
                {
                    if (filled >= size) break;
                    byte[] s = Sector(id);
                    int count = Math.Min(sectorSize, size - filled);
                    Array.Copy(s, 0, result, filled, count);
                    filled += count;
                }
            return filled == size ? result : result[..filled];
        }
    }
}

// Read tools read .xls, .xlsb and .doc through a server-owned .xlsx/.docx snapshot that a
// Folira-owned Office saves from a private copy (Office.RunAsync, convert mode: owned
// process, shared lane, timeout and quarantine). HTML saved under one of these names, or as
// .htm/.html, is converted without Office by HtmlConversion into a .docx snapshot in the same
// cache, and into a second one with its tables as worksheets when a workbook read asks for
// them; an OpenXML package under a legacy name is read directly. Snapshots are cached by path
// and revision (at most 4, 10 minutes each, deleted on expiry and shutdown), so paging does not
// convert again. The original file is only read, never opened by Office; its revision stays
// the identity.
public sealed class LegacyConversions : IDisposable
{
    public const int MaxEntries = 4;
    public static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(10);
    // A conversion keeps running when the request that started it is cancelled (a client
    // timeout, for example), so a retry finds the finished snapshot instead of starting over.
    internal static TimeSpan Timeout { get; set; } = TimeSpan.FromSeconds(120);

    sealed class Entry(string source, string revision, ArtifactLease lease, SourceLease content, bool macros, double convertMs, string? contentFormat = null, bool sheets = false, IReadOnlyList<HtmlSheet>? tables = null)
    {
        public string Source { get; } = source;
        public string Revision { get; } = revision;
        public ArtifactLease Lease { get; } = lease;
        public SourceLease Content { get; } = content;
        public bool Macros { get; } = macros;
        public double ConvertMs { get; } = convertMs;
        // "html" for a snapshot converted without Office; null for an Office conversion.
        public string? ContentFormat { get; } = contentFormat;
        // An HTML file has two snapshots: the document, and (Sheets) its tables as worksheets.
        // Tables lists those worksheets for the document snapshot.
        public bool Sheets { get; } = sheets;
        public IReadOnlyList<HtmlSheet>? Tables { get; } = tables;
        public long Created { get; } = Stopwatch.GetTimestamp();
        public int Pins;
        public bool Expired, Removed;
    }

    sealed class Pin(Action release) : IDisposable
    {
        int done;
        public void Dispose() { if (Interlocked.Exchange(ref done, 1) == 0) release(); }
    }

    readonly FilePolicy policy;
    readonly object gate = new();
    readonly List<Entry> entries = [];
    readonly Dictionary<string, Task<Entry>> pending = new(StringComparer.Ordinal);
    readonly Timer timer;
    bool disposed;

    public LegacyConversions(FilePolicy policy)
    {
        this.policy = policy;
        timer = new Timer(_ => { lock (gate) Expire(); }, null, 1000, 1000);
    }

    // Extensions whose content decides how they are read.
    public static bool Needed(string path) => Path.GetExtension(path).ToLowerInvariant() is ".xls" or ".xlsb" or ".doc" or ".htm" or ".html";

    internal static bool HtmlName(string path) => Path.GetExtension(path).ToLowerInvariant() is ".htm" or ".html";

    // A cheap look at the first bytes before the source is opened (routing and the size
    // question); null when the file cannot be read now, which the source open then reports.
    internal static ContentKind? Peek(string path)
    {
        try { return ContentSniff.Of(PathGuard.Peek(path, ContentSniff.HeadBytes), HtmlName(path)); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or FoliraException) { return null; }
    }

    // HTML content under any name the read tools sniff: read as a document.
    internal static bool IsHtml(string path) => Needed(path) && Peek(path) == ContentKind.Html;

    // How a read tool uses the file: an Office conversion copies and loads it (Process); HTML
    // and OpenXML content are read (Read). An unreadable peek counts as Process, the stricter use.
    internal static SourceUse UseOf(string path)
    {
        if (!Needed(path) || HtmlName(path)) return SourceUse.Read;
        return Peek(path) switch
        {
            ContentKind.Html or ContentKind.Text or ContentKind.Binary => SourceUse.Read,
            ContentKind.Zip when !Path.GetExtension(path).Equals(".xlsb", StringComparison.OrdinalIgnoreCase) => SourceUse.Read,
            _ => SourceUse.Process,
        };
    }

    enum Route { Office, Html, Direct }

    // What reads the held source, decided from its bytes: a compound file (or an .xlsb package)
    // goes to Office, HTML to HtmlConversion, an OpenXML package of the expected family is read
    // directly; anything else is refused before any conversion.
    static (Route Route, string? Format) Classify(SourceLease source, string extension)
    {
        byte[] head = new byte[ContentSniff.HeadBytes];
        source.Stream.Position = 0;
        int read = source.Stream.ReadAtLeast(head, head.Length, throwOnEndOfStream: false);
        source.Stream.Position = 0;
        bool htmlName = extension is ".htm" or ".html";
        var kind = ContentSniff.Of(head.AsSpan(0, read), htmlName);
        if (kind == ContentKind.Html) return (Route.Html, "html");
        if (kind == ContentKind.Compound && !htmlName) return (Route.Office, null);
        if (kind == ContentKind.Zip && !htmlName)
        {
            bool word, workbook, binary;
            using (var package = ReadingPackage.Open(source.ContentPath))
            {
                word = package.GetEntry("word/document.xml") is not null;
                workbook = package.GetEntry("xl/workbook.xml") is not null;
                binary = package.GetEntry("xl/workbook.bin") is not null;
            }
            if (extension == ".doc" && word) return (Route.Direct, "docx");
            if (extension is ".xls" or ".xlsb" && workbook) return (Route.Direct, "xlsx");
            if (extension == ".xlsb" && binary) return (Route.Office, null);
            string? modern = word ? ".docx (or .docm if it has macros)" : workbook ? ".xlsx (or .xlsm if it has macros)" : binary ? ".xlsb" : null;
            throw new FoliraException("unsupported_format",
                modern is null ? $"This {extension} file is a ZIP package without a Word document or Excel workbook part."
                    : $"This {extension} file is an OpenXML package of another type ({(word ? "a Word document" : "an Excel workbook")}).",
                modern is null ? "Open it in the program that created it and save it as .xlsx or .docx, then read that copy." : $"Rename it to {modern} and read it directly.");
        }
        throw LegacyContainer.NotReadable(extension, kind);
    }

    public object State { get { lock (gate) return new { entries = entries.Count, converting = pending.Count, maxEntries = MaxEntries, lifetimeSeconds = Lifetime.TotalSeconds }; } }

    static string Key(string path, string revision) => path.ToUpperInvariant() + "|" + revision;

    // Makes sure a converted snapshot of the current revision exists and pins it until the
    // returned value is disposed. Returns null for formats read directly. sheets asks for the
    // tables of an HTML file as worksheets; other formats have one snapshot whatever it says.
    public async Task<IDisposable?> PrepareAsync(string path, string? expectedRevision, CancellationToken ct, bool sheets = false)
    {
        if (!Needed(path)) return null;
        string extension = Path.GetExtension(path).ToLowerInvariant();
        Task<Entry>? task = null;
        bool office = true;
        using (var source = policy.OpenReadSource(path, expectedRevision))
        {
            var (route, _) = Classify(source, extension);
            if (route == Route.Direct) return null;
            office = route == Route.Office;
            sheets &= route == Route.Html;
            string key = Key(source.Path, source.Revision) + (sheets ? "|sheets" : "");
            lock (gate)
            {
                ObjectDisposedException.ThrowIf(disposed, this);
                Expire();
                if (Find(source.Path, source.Revision, sheets) is { } hit) return PinOf(hit);
                pending.TryGetValue(key, out task);
            }
            if (task is null)
            {
                // The size question was asked for the content seen before the file was opened.
                if (office && source.Use != SourceUse.Process)
                    throw new FoliraException("source_changed", "The file changed while Folira checked its content.", "Retry the request.");
                var stage = new ArtifactLease(policy);
                try
                {
                    string input = Path.Combine(stage.DirectoryPath, "source" + extension);
                    var facts = new LegacyContainer.Facts(false, false);
                    if (office)
                    {
                        // A private copy, checked before Office sees it; the original is released
                        // before Office starts and is never opened, locked or saved by Office.
                        using (var copy = new FileStream(input, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                        {
                            source.Stream.Position = 0;
                            await source.Stream.CopyToAsync(copy, ct);
                            copy.Flush(true);
                        }
                        source.Verify();
                        facts = LegacyContainer.Check(input, extension);
                    }
                    TaskCompletionSource<Entry>? owned = null;
                    lock (gate)
                    {
                        ObjectDisposedException.ThrowIf(disposed, this);
                        if (!pending.TryGetValue(key, out task))
                        {
                            owned = new TaskCompletionSource<Entry>(TaskCreationOptions.RunContinuationsAsynchronously);
                            pending[key] = task = owned.Task;
                        }
                    }
                    if (owned is not null)
                    {
                        var mine = stage;
                        stage = null;
                        // HTML is converted from the held source, in this request.
                        if (office) _ = ConvertAsync(owned, key, source.Path, source.Revision, mine, input, extension, facts);
                        else await ConvertHtmlAsync(owned, key, source, mine, sheets, ct);
                    }
                }
                finally { stage?.Dispose(); }
            }
        }
        if (!task.IsCompleted) NativeProgress.Report(office ? "Converting a private copy of the " + extension + " file through Office" : "Waiting for the HTML conversion of the file");
        var entry = await task.WaitAsync(ct);
        lock (gate)
        {
            if (entry.Removed) throw new FoliraException("source_changed", "The converted copy was removed before it could be read.", "Retry the request.");
            return PinOf(entry);
        }
    }

    // HTML: a managed conversion of the held source (no Office, nothing fetched) into an
    // internal .docx, or an .xlsx of its tables. A cancelled or failed conversion is not cached.
    async Task ConvertHtmlAsync(TaskCompletionSource<Entry> completion, string key, SourceLease source, ArtifactLease stage, bool sheets, CancellationToken ct)
    {
        bool owned = true;
        try
        {
            string output = Path.Combine(stage.DirectoryPath, sheets ? HtmlSheets.FileName : "converted.docx");
            var clock = Stopwatch.StartNew();
            NativeProgress.Report("Reading the HTML file without Office");
            var tables = await Task.Run(() => sheets
                ? HtmlConversion.ConvertSheets(source.Stream, output, ct, NativeProgress.Report)
                : HtmlConversion.Convert(source.Stream, output, ct, NativeProgress.Report).Sheets, ct);
            source.Verify();
            var content = new SourceLease(output, null, policy.InternalSourceBytes);
            var entry = new Entry(source.Path, source.Revision, stage, content, false, clock.Elapsed.TotalMilliseconds, "html", sheets, tables);
            owned = false;
            Store(key, entry);
            completion.SetResult(entry);
        }
        catch (Exception e)
        {
            lock (gate) pending.Remove(key);
            if (owned) stage.Dispose();
            completion.TrySetException(e);
        }
    }

    // Adds a finished snapshot to the cache: older revisions of the same file leave it, and
    // the oldest unpinned entries go above MaxEntries.
    void Store(string key, Entry entry)
    {
        lock (gate)
        {
            pending.Remove(key);
            if (disposed) { Remove(entry); throw new ObjectDisposedException(nameof(LegacyConversions)); }
            // An older revision of the same file is no longer readable through the cache; the other
            // snapshot of the same HTML revision is.
            foreach (var old in entries.Where(e => e.Source.Equals(entry.Source, StringComparison.OrdinalIgnoreCase) && (e.Revision != entry.Revision || e.Sheets == entry.Sheets)).ToArray())
            {
                old.Expired = true;
                if (old.Pins == 0) Remove(old);
            }
            entries.Add(entry);
            foreach (var oldest in entries.Where(e => e.Pins == 0 && e != entry).ToArray())
                if (entries.Count > MaxEntries) Remove(oldest);
        }
    }

    async Task ConvertAsync(TaskCompletionSource<Entry> completion, string key, string source, string revision, ArtifactLease stage, string input, string extension, LegacyContainer.Facts facts)
    {
        bool retained = false, owned = true;
        try
        {
            bool word = extension == ".doc";
            string output = Path.Combine(stage.DirectoryPath, "converted" + (word ? ".docx" : ".xlsx"));
            var clock = Stopwatch.StartNew();
            var late = stage;
            string result = await Office.RunAsync(word ? "word" : "excel", input, output, "A1:A1", cancellationToken: CancellationToken.None,
                onLateCompletion: () => late.Dispose(), timeoutOverride: Timeout, mode: "convert");
            double convertMs = clock.Elapsed.TotalMilliseconds;
            using (var response = JsonDocument.Parse(result))
            {
                var root = response.RootElement;
                retained = root.TryGetProperty("resourcesRetained", out var held) && held.ValueKind == JsonValueKind.True;
                if (!root.GetProperty("success").GetBoolean())
                    throw Failure(root.TryGetProperty("code", out var code) && code.ValueKind == JsonValueKind.String ? code.GetString()! : "native_failed", extension, facts);
            }
            File.Delete(input);
            var content = new SourceLease(output, null, policy.InternalSourceBytes);
            try
            {
                using var package = ReadingPackage.Open(output);
                _ = ReadingPackage.Load(package, word ? "word/document.xml" : "xl/workbook.xml");
            }
            catch { content.Dispose(); throw; }
            var entry = new Entry(source, revision, stage, content, facts.Macros, convertMs);
            owned = false;
            Store(key, entry);
            completion.SetResult(entry);
        }
        catch (Exception e)
        {
            lock (gate) pending.Remove(key);
            if (!retained && owned) stage.Dispose();
            completion.TrySetException(e);
        }
    }

    static FoliraException Failure(string code, string extension, LegacyContainer.Facts facts)
    {
        string office = extension == ".doc" ? "Word" : "Excel", modern = extension == ".doc" ? "Word Document (.docx)" : "Excel Workbook (.xlsx)";
        string manual = $"Open it in {office} and save it as an {modern}, then read that copy.";
        return code switch
        {
            "backend_unavailable" => new(code, $"Reading a {extension} file converts a private copy through Microsoft {office}, which is unavailable or disabled for this server.", manual),
            "office_open_refused" when facts.FilePass => LegacyContainer.Protected(extension),
            "office_open_refused" => new("conversion_refused", $"{office} refused to open the file without a prompt: it may be password-protected, damaged, or blocked by the Trust Center File Block settings. Nothing was repaired or saved.", $"If the file opens in {office}, save it as an {modern} and read that copy."),
            "office_repaired" => new("conversion_refused", $"{office} could open the file only by repairing it; a repaired copy is not read.", $"Open it in {office}, check the repaired content and save it as an {modern}, then read that copy."),
            _ => new(code, $"The {office} conversion did not complete ({code}); no content was read.", "Retry later; capabilities shows whether Office is busy or quarantined. Alternatively: " + manual),
        };
    }

    // Points a read of the original file at its converted snapshot. The caller pinned the
    // snapshot with PrepareAsync; a missing one means the file changed after that. An OpenXML
    // package under a legacy name needs no snapshot and is read in place.
    internal void Attach(SourceLease lease, bool sheets = false)
    {
        if (!Needed(lease.Path)) return;
        lock (gate)
        {
            if (Find(lease.Path, lease.Revision, sheets, includeExpired: true) is { } entry)
            {
                if (entry.ContentFormat is null) lease.UseConverted(entry.Content.Path, entry.Macros);
                else lease.UseSnapshot(entry.Content.Path, entry.ContentFormat, entry.Sheets ? null : entry.Tables);
                return;
            }
        }
        var (route, format) = Classify(lease, Path.GetExtension(lease.Path).ToLowerInvariant());
        if (route != Route.Direct) throw new FoliraException("source_changed", "The file changed while Folira was converting it.", "Retry the request.");
        lease.UseDirect(format!);
    }

    // A pinned snapshot stays readable after it expires, until its last pin is released.
    // An Office conversion answers both kinds of read; an HTML snapshot only its own.
    Entry? Find(string path, string revision, bool sheets, bool includeExpired = false)
        => entries.Where(e => !e.Removed && (includeExpired || !e.Expired) && (e.ContentFormat is null || e.Sheets == sheets) && e.Source.Equals(path, StringComparison.OrdinalIgnoreCase) && e.Revision == revision).OrderBy(e => e.Expired).FirstOrDefault();

    IDisposable PinOf(Entry entry)
    {
        entry.Pins++;
        return new Pin(() =>
        {
            lock (gate)
            {
                entry.Pins--;
                if (entry.Pins == 0 && (entry.Expired || disposed) && !entry.Removed) Remove(entry);
            }
        });
    }

    void Expire()
    {
        foreach (var entry in entries.Where(e => Stopwatch.GetElapsedTime(e.Created) >= Lifetime).ToArray())
        {
            entry.Expired = true;
            if (entry.Pins == 0) Remove(entry);
        }
    }

    // Verification: makes every cached snapshot expire now, as after 10 minutes.
    internal void ExpireAll()
    {
        lock (gate)
            foreach (var entry in entries.ToArray())
            {
                entry.Expired = true;
                if (entry.Pins == 0) Remove(entry);
            }
    }

    internal double? LastConvertMs(string path) { lock (gate) return entries.LastOrDefault(e => e.Source.Equals(path, StringComparison.OrdinalIgnoreCase))?.ConvertMs; }

    void Remove(Entry entry)
    {
        entries.Remove(entry);
        entry.Removed = true;
        entry.Content.Dispose();
        entry.Lease.Dispose();
    }

    public void Dispose()
    {
        lock (gate)
        {
            if (disposed) return;
            disposed = true;
            timer.Dispose();
            foreach (var entry in entries.Where(e => e.Pins == 0).ToArray()) Remove(entry);
        }
    }
}
