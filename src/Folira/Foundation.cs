using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Protocol;

namespace Folira;

public sealed class FoliraException(string code, string message, string action) : Exception(message)
{
    public string Code { get; } = code;
    public string Action { get; } = action;
}

// A request mistake whose message Folira wrote itself: it names the argument and what it
// accepts, so it is returned to the caller. Any other ArgumentException (framework or library)
// keeps the generic invalid_input text, because its message is not ours to vouch for.
public sealed class InputException(string message, string? action = null) : ArgumentException(message)
{
    public const string DefaultAction = "Correct the named argument; capabilities lists allowed values and limits.";
    public string Action { get; } = action ?? DefaultAction;
}

public static class Contract
{
    internal static FoliraException UnsupportedFormat(string path, string supported)
    {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        string named = extension.Length is > 0 and <= 16 ? extension : "This file type";
        string hint = extension is ".csv" or ".tsv"
            ? "Reading .csv and .tsv files is supported by inspect, read, search, find_rows and compare. To change, render or recalculate the data, save it in Excel as an Excel Workbook (.xlsx) and use that copy."
            : extension is ".xls" or ".xlsm" or ".xlsb"
            ? "Reading .xlsm, .xls and .xlsb files is supported by inspect, read, search, find_rows, compare and read_workbook_image (HTML saved as .xls is read as a document, its tables also as sheets table1, table2, ...). To change, render or recalculate the data, save it in Excel as an Excel Workbook (.xlsx) and use that copy."
            : extension is ".doc" or ".docm"
            ? "Reading .docm and .doc files (also HTML saved as .doc) is supported by inspect, read, search, compare, read_word_image and export_word_markdown. To change or render the document, save it in Word as a Word Document (.docx) and use that copy."
            : extension is ".htm" or ".html"
            ? "Reading .htm and .html files is supported by inspect, read, search, find_rows, compare, read_word_image and export_word_markdown. To edit or render it, save it in Word as .docx or in Excel as .xlsx and use that copy."
            : extension is ".rtf" or ".odt"
                ? "Open it in Word and save it as a Word Document (.docx), then retry."
                : "Save the document as .xlsx or .docx, then retry.";
        return new FoliraException("unsupported_format", $"{named} is not supported here; this tool accepts {supported}.", hint);
    }
    public const int MaxJsonBytes = 512_000;
    // Tool results are read by agents, not embedded in HTML: escape only what JSON requires
    // (quotes, backslashes, control characters), so <, >, &, ' and non-ASCII text such as accented
    // letters, dashes or curly quotes are sent as themselves instead of six-character \uXXXX
    // escapes. The encoder still escapes a few invisible characters such as NBSP.
    public static readonly JsonSerializerOptions OutputJson = new() { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    public const long DefaultMaxSourceBytes = 128_000_000;
    internal static void CheckSourceSize(long length, long limit)
    {
        if (length > limit)
            throw new FoliraException("source_limit", FormattableString.Invariant($"File exceeds the configured limit of {limit} bytes."), "Use a smaller file or raise --max-source-bytes in the MCP server launch arguments; capabilities shows limits.sourceBytes.");
    }
    public static CallToolResult Result(string requestId, object? data = null, Exception? error = null, ImageContentBlock? image = null)
    {
        object? problem = null;
        if (error is not null)
        {
            var f = error as FoliraException;
            var (code, message, action) = error switch
            {
                FileNotFoundException or DirectoryNotFoundException => ("file_not_found", "The requested saved file does not exist.", "Choose an existing file inside a configured root."),
                UnauthorizedAccessException => ("access_denied", "File access was refused.", "Check root policy and filesystem permissions."),
                InputException input => ("invalid_input", input.Message, input.Action),
                ArgumentException => ("invalid_input", "Input is outside the supported bounds.", "Check argument names, allowed values and limits in capabilities."),
                InvalidDataException or System.Xml.XmlException => ("invalid_document", "The document package is invalid or exceeds supported limits.", "Use a valid supported document or a smaller selection."),
                SourceInUseException => ("file_busy", "The file is open in another program that blocks reading.", "Save and close it there, or copy it and read the copy."),
                IOException => ("file_busy", "The file could not be read consistently.", "Close conflicting writers and retry."),
                OperationCanceledException => ("cancelled", "Request cancelled before completion.", "Retry when ready."),
                _ => ("operation_failed", "Operation failed; no successful result is claimed.", "Run doctor and retry with a supported synthetic document.")
            };
            problem = new { code = f?.Code ?? code, message = f?.Message ?? message, action = (f?.Action ?? action) + ReportKinds.Hint(f?.Code ?? code) };
            Console.Error.WriteLine(JsonSerializer.Serialize(new { level = "warning", requestId, code = f?.Code ?? code }));
        }
        // Success carries only data: automatic issue reports record failed calls only, so a
        // success requestId would never match anything. Failures keep it for report_issue.
        // A failure may still carry data, such as the recovery paths of an interrupted write.
        var envelope = new Dictionary<string, object?> { ["success"] = error is null };
        if (error is not null) envelope["requestId"] = requestId;
        if (data is not null) envelope["data"] = data;
        if (error is not null) envelope["error"] = problem;
        string json = JsonSerializer.Serialize(envelope, OutputJson);
        if (System.Text.Encoding.UTF8.GetByteCount(json) > MaxJsonBytes)
            return Result(requestId, error: new FoliraException("output_limit", "Selected content exceeds the 512 KB JSON response limit.", "Request fewer rows or paragraphs."));
        return new CallToolResult { IsError = error is not null, Content = image is null ? [new TextContentBlock { Text = json }] : [new TextContentBlock { Text = json }, image] };
    }
    public static void Range(string range)
    {
        var m = Regex.Match(range ?? "", @"^([A-Z]{1,3})([1-9][0-9]{0,6}):([A-Z]{1,3})([1-9][0-9]{0,6})$");
        if (!m.Success) throw new InputException("range must be an uppercase rectangle such as A1:D10.");
        int Col(string s) => s.Aggregate(0, (n, c) => n * 26 + c - 'A' + 1);
        int a = Col(m.Groups[1].Value), b = int.Parse(m.Groups[2].Value), c = Col(m.Groups[3].Value), d = int.Parse(m.Groups[4].Value);
        // Pagination of deep Excel rows is unbounded even for tiny selections (M0 evidence).
        if (a > c || b > d || c > 256 || d > 200 || (long)(c - a + 1) * (d - b + 1) > 10000)
            throw new FoliraException("selection_limit", "Preview is limited to the first 200 rows, 256 columns and 10000 cells.", "Choose an explicit rectangle within absolute row200/column256 and10000cells; deep Excel pagination remains unsupported.");
    }
}

public sealed class FilePolicy
{
    public string[] Roots { get; }
    public string[] Denied { get; }
    public bool LocalAccess { get; }
    // Files up to this size are processed without asking; LargeFiles handles larger ones.
    public long MaxSourceBytes { get; }
    public LargeFiles LargeFiles { get; }
    // Server-owned files (converted snapshots, staged outputs, renamed checkpoints) derive from a
    // source that already passed LargeFiles; they are bounded by the processing ceiling only.
    internal long InternalSourceBytes => LargeFiles.HardProcess;
    readonly System.Collections.Concurrent.ConcurrentDictionary<string, byte> internalPaths = new(StringComparer.OrdinalIgnoreCase);
    public FilePolicy(IEnumerable<string> roots) : this(false, roots, []) { }
    public FilePolicy(bool localAccess, IEnumerable<string> allow, IEnumerable<string> deny, long maxSourceBytes = Contract.DefaultMaxSourceBytes)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxSourceBytes);
        MaxSourceBytes = maxSourceBytes;
        LargeFiles = new LargeFiles(maxSourceBytes);
        LocalAccess = localAccess;
        Roots = allow.Select(Canonical).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        Denied = deny.Select(Canonical).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        if (!localAccess && Roots.Length == 0) throw new FoliraException("roots_required", "Restricted access requires an allowlist.", "Pass --allow or --root with an existing absolute directory, or select --access local.");
        foreach (string root in Roots) { if (!Directory.Exists(root)) throw new FoliraException("invalid_root", "Configured root directory does not exist.", "Create or choose an existing regular local directory."); using var guard = PathGuard.Open(root, true); }
    }
    static bool Within(string path, string root) => path.Equals(root, StringComparison.OrdinalIgnoreCase) || path.StartsWith(Path.EndsInDirectorySeparator(root) ? root : root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
    internal string[] InternalDirectories => internalPaths.Keys.ToArray();
    internal string InternalParent
    {
        get { string parent = Canonical(Path.GetTempPath()); if (parent == Path.GetPathRoot(parent)) throw new FoliraException("invalid_cache", "Internal cache cannot use a drive root.", "Configure a regular user temporary directory."); return parent; }
    }
    internal void RegisterInternal(string path) => internalPaths.TryAdd(path, 0);
    internal void UnregisterInternal(string path) => internalPaths.TryRemove(path, out _);
    internal static string Canonical(string path)
    {
        if (path is not null && path.Length > LongPath.MaxLength) throw LongPath.TooLong();
        if (string.IsNullOrWhiteSpace(path) || !Regex.IsMatch(path, @"^[A-Za-z]:[\\/]") || path[2..].Contains(':') || path.Any(c => c < 32) || path.Contains('*') || path.Contains('?'))
            throw new FoliraException("invalid_path", "Use an absolute local drive path; UNC, device paths and alternate streams are refused.", "Choose a local path inside a configured root.");
        var parts = path[3..].Split(['\\', '/'], StringSplitOptions.RemoveEmptyEntries);
        if (parts.Any(p => p is "." or ".." || p.EndsWith(' ') || p.EndsWith('.') || Regex.IsMatch(p, @"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)", RegexOptions.IgnoreCase)))
            throw new FoliraException("invalid_path", "Traversal, ambiguous names and device names are refused.", "Use a canonical absolute path.");
        if (parts.Any(p => p.Length > LongPath.MaxComponentLength)) throw LongPath.ComponentTooLong();
        string full = Path.GetFullPath(path);
        if (new DriveInfo(Path.GetPathRoot(full)!).DriveType == DriveType.Network)
            throw new FoliraException("unsupported_volume", "Mapped network drives are not local-file access.", "Copy the document to a regular local drive; UNC and mapped shares remain unsupported.");
        return Path.TrimEndingDirectorySeparator(full);
    }
    public string Authorize(string path)
    {
        path = Canonical(path);
        if (internalPaths.Keys.Any(root => Within(path, root)))
            throw new FoliraException("internal_path", "Server-owned internal cache is not a public document path.", "Use the render artifact retrieval tool or an explicit persisted export.");
        if (Denied.Any(root => Within(path, root)))
            throw new FoliraException("access_denied", "The requested path is denied by server policy.", "Choose a path outside configured deny rules.");
        if (!LocalAccess && !Roots.Any(root => Within(path, root)))
            throw new FoliraException("out_of_root", "The requested path is outside configured allow rules.", "Choose a file inside a server-authorized allow directory.");
        return path;
    }
    public SourceLease OpenRenderSource(string path, string? expectedRevision = null)
    {
        path = Authorize(path);
        if (Path.GetExtension(path).ToLowerInvariant() is not (".xlsx" or ".docx" or ".pdf")) throw Contract.UnsupportedFormat(path, ".xlsx, .docx and .pdf");
        return new SourceLease(path, expectedRevision, this, SourceUse.Process);
    }
    // The read tools (inspect, read, search, find_rows, compare, read_word_image) also read
    // delimited text, macro-enabled and legacy files (ReadFormats); write, native and render
    // tools open sources through OpenSource and keep refusing them.
    public SourceLease OpenReadSource(string path, string? expectedRevision = null)
    {
        path = Authorize(path);
        _ = ReadFormats.Of(path);
        // Binary legacy files are copied and converted through Office, so they are processed, not
        // just read; HTML and OpenXML content under the same names is read (LegacyConversions.UseOf).
        return new SourceLease(path, expectedRevision, this, LegacyConversions.UseOf(path));
    }
    public SourceLease OpenSource(string path, string? expectedRevision = null)
    {
        path = Authorize(path);
        if (Path.GetExtension(path).ToLowerInvariant() is not (".xlsx" or ".docx")) throw Contract.UnsupportedFormat(path, ".xlsx and .docx");
        return new SourceLease(path, expectedRevision, this, SourceUse.Process);
    }
    // A file this request wrote itself (a staged output, the renamed checkpoint, the published
    // output): checked against the processing ceiling, never asked about.
    internal SourceLease OpenOwnedSource(string path, string? expectedRevision = null)
    {
        path = Authorize(path);
        if (Path.GetExtension(path).ToLowerInvariant() is not (".xlsx" or ".docx")) throw Contract.UnsupportedFormat(path, ".xlsx and .docx");
        return new SourceLease(path, expectedRevision, InternalSourceBytes, this);
    }
}

// Each ancestor is opened without delete sharing before checking attributes. This prevents
// rename/reparse substitution for the lifetime of the source/artifact operation.
public sealed class PathGuard : IDisposable
{
    readonly List<SafeFileHandle> handles = [];
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetFileInformationByHandle(SafeFileHandle handle, out FileInformation info);
    [StructLayout(LayoutKind.Sequential)]
    struct FileInformation
    {
        public uint Attributes; public System.Runtime.InteropServices.ComTypes.FILETIME Creation, Access, Write;
        public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }
    public static PathGuard Open(string path, bool directory)
    {
        var guard = new PathGuard();
        try
        {
            string cursor = Path.GetPathRoot(path)!;
            var components = path[cursor.Length..].Split(Path.DirectorySeparatorChar, StringSplitOptions.RemoveEmptyEntries);
            foreach (var part in new[] { "" }.Concat(components))
            {
                if (part.Length != 0) cursor = Path.Combine(cursor, part);
                bool isLast = cursor.Equals(path, StringComparison.OrdinalIgnoreCase);
                if (isLast && !directory) break;
                var h = CreateFile(LongPath.Win32(cursor), 1, 3, IntPtr.Zero, 3, 0x02200000, IntPtr.Zero); // backup semantics + open reparse point
                if (h.IsInvalid) { int error = Marshal.GetLastWin32Error(); h.Dispose(); throw new IOException("Cannot lock directory", new System.ComponentModel.Win32Exception(error)); }
                guard.handles.Add(h);
                if (!GetFileInformationByHandle(h, out var info)) throw new IOException("Cannot inspect directory");
                if ((info.Attributes & 0x400) != 0) throw new FoliraException("reparse_point", "Reparse points, junctions and symlinks are refused.", "Choose a regular directory and file inside a configured root.");
            }
            return guard;
        }
        catch { guard.Dispose(); throw; }
    }
    public static FileStream OpenRead(string path) => new(OpenChecked(path, 1), FileAccess.Read);

    // The first bytes of a file, to decide how it is read before it is opened as a source. Read,
    // write and delete sharing: a look never blocks or fails because another program has it open.
    internal static byte[] Peek(string path, int count)
    {
        using var guard = Open(path, false);
        using var stream = new FileStream(OpenChecked(path, 7), FileAccess.Read);
        byte[] buffer = new byte[count];
        int read = stream.ReadAtLeast(buffer, count, throwOnEndOfStream: false);
        return buffer[..read];
    }

    // FILE_SHARE_READ only: the held source cannot be written while Folira reads it. A
    // program that already holds the file for writing (Excel or Word with the document
    // open) makes this open fail with a sharing violation.
    static SafeFileHandle OpenChecked(string path, uint share)
    {
        var h = CreateFile(LongPath.Win32(path), 0x80000000, share, IntPtr.Zero, 3, 0x00200000, IntPtr.Zero);
        if (h.IsInvalid)
        {
            int error = Marshal.GetLastWin32Error(); h.Dispose();
            if (error is 2 or 3) throw new FileNotFoundException("Source file missing");
            if (error == 5) throw new UnauthorizedAccessException();
            if (error is 32 or 33) throw new SourceInUseException();
            throw new IOException("Source cannot be locked");
        }
        try
        {
            if (!GetFileInformationByHandle(h, out var info)) throw new IOException("Cannot inspect source");
            if ((info.Attributes & 0x400) != 0) throw new FoliraException("reparse_point", "Reparse source files are refused.", "Use a regular saved file.");
            if ((info.Attributes & (0x1000 | 0x40000 | 0x400000)) != 0) throw new FoliraException("offline_file", "Offline or recall-on-access source is unsupported.", "Use a regular locally available file outside cloud reparse directories.");
            return h;
        }
        catch { h.Dispose(); throw; }
    }

    // Copies a source that another program holds open into a new private file and returns
    // that copy held like any source. The original is opened with read, write and delete
    // sharing only for the copy itself, so the other program can keep saving; an identity
    // or version change during the copy is refused instead of returning a mixed snapshot.
    internal static FileStream Snapshot(string path, string target, Action<FileStream> checkSize)
    {
        SafeFileHandle h;
        try { h = OpenChecked(path, 7); }
        catch (SourceInUseException)
        {
            throw new FoliraException("file_busy", "The file is locked by another program that refuses read access.", "Save and close the document in the other program, or copy it and read the copy.");
        }
        using (var from = new FileStream(h, FileAccess.Read))
        {
            string before = Fingerprint(from);
            checkSize(from);
            using (var copy = new FileStream(target, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                from.CopyTo(copy);
                copy.Flush(true);
            }
            if (Fingerprint(from) != before)
                throw new FoliraException("source_changed", "The file was being saved while Folira copied it.", "Retry after the other program finishes saving.");
        }
        return OpenRead(target);
    }
    internal static string Fingerprint(FileStream stream) { if (!GetFileInformationByHandle(stream.SafeFileHandle, out var info)) throw new IOException("Cannot validate held handle"); return $"{info.Volume}:{info.IndexHigh}:{info.IndexLow}:{info.SizeHigh}:{info.SizeLow}:{info.Write.dwHighDateTime}:{info.Write.dwLowDateTime}:{info.Attributes}"; }
    public void Dispose() { foreach (var h in handles) h.Dispose(); }
}

// Raised when another process holds the source in a way that excludes Folira's read lock.
public sealed class SourceInUseException() : IOException("Source is open in another program");

public sealed class SourceLease : IDisposable
{
    readonly PathGuard guard;
    readonly ArtifactLease? snapshot;
    internal static long HashPasses;
    // Leases open now: while one holds a file, the file cannot change, so its revision describes
    // what is read from ContentPath (CsvScans binds cached scans to it).
    static readonly System.Collections.Concurrent.ConcurrentDictionary<SourceLease, byte> held = new();
    internal static (string Path, string Revision)? Held(string contentPath)
    {
        foreach (var lease in held.Keys)
            if (lease.ContentPath.Equals(contentPath, StringComparison.OrdinalIgnoreCase)) return (lease.Path, lease.Revision);
        return null;
    }
    public FileStream Stream { get; }
    // The public identity of the source: paths, cache keys and responses use this.
    public string Path { get; }
    // The file to reopen by path for reading: Path itself, or a private snapshot of the
    // last saved version when another program holds Path open for writing.
    public string ContentPath { get; private set; }
    public string Revision { get; }
    public bool OpenElsewhere => snapshot is not null;
    // The extension of a legacy file read through its converted .xlsx/.docx snapshot
    // (ContentPath); Path and Revision still name the original file.
    public string? ConvertedFrom { get; private set; }
    // Macros found in the original container when it was converted.
    internal bool ConvertedMacros { get; private set; }
    // What the bytes of a file under a legacy or .htm/.html name hold when that differs from its
    // extension: "html" (read through a snapshot converted without Office), or "docx"/"xlsx" (an
    // OpenXML package read in place).
    public string? ContentFormat { get; private set; }
    // How the size check treated the file (LargeFiles): read, or processed (copied and loaded).
    internal SourceUse Use { get; }
    internal void UseConverted(string contentPath, bool macros)
    {
        ContentPath = contentPath;
        ConvertedFrom = System.IO.Path.GetExtension(Path).ToLowerInvariant();
        ConvertedMacros = macros;
    }
    // The worksheets an HTML file read as a document also has (inspect lists them).
    internal IReadOnlyList<HtmlSheet>? HtmlTables { get; private set; }
    internal void UseSnapshot(string contentPath, string contentFormat, IReadOnlyList<HtmlSheet>? tables = null)
    {
        ContentPath = contentPath;
        ContentFormat = contentFormat;
        HtmlTables = tables;
    }
    internal void UseDirect(string contentFormat) => ContentFormat = contentFormat;
    // Source identity for responses: the caller already knows the path it passed, so only the
    // revision, plus what was read when the source is open in another program.
    public object Identity => OpenElsewhere ? new { revision = Revision, openElsewhere = OpenElsewhereNote } : (object)new { revision = Revision };
    internal const string OpenElsewhereNote = "The file is open in another program; Folira read a private copy of its last saved version. Unsaved changes in that program are not included.";
    // A fixed byte limit: internal files and callers without a policy.
    public SourceLease(string path, string? expected, long maxSourceBytes = Contract.DefaultMaxSourceBytes, FilePolicy? policy = null)
        : this(path, expected, policy, (_, stream) => Contract.CheckSourceSize(stream.Length, maxSourceBytes), SourceUse.Process) { }
    // A user's file: up to the configured limit, or larger once the user approved it (LargeFiles).
    internal SourceLease(string path, string? expected, FilePolicy policy, SourceUse use)
        : this(path, expected, policy, (checkedPath, stream) => policy.LargeFiles.Check(checkedPath, stream, use), use) { }
    SourceLease(string path, string? expected, FilePolicy? policy, Action<string, FileStream> checkSize, SourceUse use)
    {
        Path = path;
        Use = use;
        ContentPath = path;
        guard = PathGuard.Open(path, false);
        try
        {
            try { Stream = PathGuard.OpenRead(path); }
            catch (SourceInUseException) when (policy is not null)
            {
                snapshot = new ArtifactLease(policy);
                ContentPath = System.IO.Path.Combine(snapshot.DirectoryPath, "source" + System.IO.Path.GetExtension(path).ToLowerInvariant());
                Stream = PathGuard.Snapshot(path, ContentPath, original => checkSize(path, original));
            }
            // A snapshot was checked on the original's handle, whose identity approvals name.
            if (snapshot is null) checkSize(path, Stream);
            Interlocked.Increment(ref HashPasses);
            Revision = "sha256:" + Convert.ToHexString(SHA256.HashData(Stream)).ToLowerInvariant();
            CallTrace.Note(path, Revision, Stream.Length);
            Stream.Position = 0;
            if (expected is not null && expected != Revision) throw new FoliraException("stale_revision", "The document revision changed.", "Read the current document and use its returned revision.");
        }
        catch { Stream?.Dispose(); snapshot?.Dispose(); guard.Dispose(); throw; }
        held.TryAdd(this, 0);
    }
    public void Verify()
    {
        Stream.Position = 0;
        Interlocked.Increment(ref HashPasses);
        if (Revision != "sha256:" + Convert.ToHexString(SHA256.HashData(Stream)).ToLowerInvariant()) throw new FoliraException("source_changed", "The source changed during processing.", "Retry with the current saved revision.");
        Stream.Position = 0;
    }
    public void Dispose() { held.TryRemove(this, out _); Stream.Dispose(); snapshot?.Dispose(); guard.Dispose(); }
}

public sealed class ArtifactLease : IDisposable
{
    readonly PathGuard guard;
    readonly PathGuard directoryGuard;
    public string DirectoryPath { get; }
    public string Id { get; } = Guid.NewGuid().ToString("N");
    public bool Retain { get; set; }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateDirectory(string path, IntPtr security);
    readonly FilePolicy policy;
    readonly bool internalCache;
    public ArtifactLease(FilePolicy policy, string? parentPath = null)
    {
        this.policy = policy;
        internalCache = parentPath is null;
        string parent = internalCache ? policy.InternalParent : policy.Authorize(parentPath!);
        guard = PathGuard.Open(parent, true);
        DirectoryPath = Path.Combine(parent, ".folira-" + Id);
        try
        {
            if (!CreateDirectory(LongPath.Win32(DirectoryPath), IntPtr.Zero)) throw new IOException("Cannot exclusively create artifact directory");
            directoryGuard = PathGuard.Open(DirectoryPath, true);
            if (internalCache) policy.RegisterInternal(DirectoryPath);
        }
        catch { guard.Dispose(); throw; }
    }
    public void Dispose()
    {
        try
        {
            if (Retain) { directoryGuard.Dispose(); guard.Dispose(); return; }
            // Delete only our known outputs, never enumerate or recursively follow a tree.
            foreach (string name in new[] { "page-0.png", "page-1.png", "page-2.png", "page-3.png", "page-4.png", "page-5.png", "page-6.png", "page-7.png", "source.pdf", "preview.pdf", "preview.png", "working.xlsx", "working.docx", "source.xlsx", "source.docx", "source.csv", "source.tsv", "source.xlsm", "source.docm", "source.xls", "source.xlsb", "source.doc", "source.htm", "source.html", "converted.xlsx", "converted.docx", HtmlSheets.FileName, "calculated.xlsx", "working-" + Id + ".xlsx" }) File.Delete(Path.Combine(DirectoryPath, name));
            directoryGuard.Dispose();
            System.IO.Directory.Delete(DirectoryPath, false);
            if (internalCache) policy.UnregisterInternal(DirectoryPath);
        }
        catch { Console.Error.WriteLine("{\"level\":\"warning\",\"code\":\"artifact_cleanup_failed\"}"); }
        directoryGuard.Dispose();
        guard.Dispose();
    }
}
