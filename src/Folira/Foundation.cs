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
        string hint = extension is ".xls" or ".xlsm" or ".xlsb" or ".csv" or ".htm" or ".html"
            ? "Open it in Excel and save it as an Excel Workbook (.xlsx), then retry; files exported as .xls are often HTML tables or legacy binary workbooks."
            : extension is ".doc" or ".docm" or ".rtf" or ".odt"
                ? "Open it in Word and save it as a Word Document (.docx), then retry."
                : "Save the document as .xlsx or .docx, then retry.";
        return new FoliraException("unsupported_format", $"{named} is not supported here; this tool accepts {supported}.", hint);
    }
    public const int MaxJsonBytes = 512_000;
    public const long DefaultMaxSourceBytes = 128_000_000;
    internal static void CheckSourceSize(long length, long limit)
    {
        if (length > limit)
            throw new FoliraException("invalid_document", FormattableString.Invariant($"File exceeds the configured limit of {limit} bytes."), "Use a smaller file or raise --max-source-bytes in the MCP server launch arguments.");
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
                IOException => ("file_busy", "The file could not be read consistently.", "Close conflicting writers and retry."),
                OperationCanceledException => ("cancelled", "Request cancelled before completion.", "Retry when ready."),
                _ => ("operation_failed", "Operation failed; no successful result is claimed.", "Run doctor and retry with a supported synthetic document.")
            };
            problem = new { code = f?.Code ?? code, message = f?.Message ?? message, action = (f?.Action ?? action) + ReportKinds.Hint(f?.Code ?? code) };
            Console.Error.WriteLine(JsonSerializer.Serialize(new { level = "warning", requestId, code = f?.Code ?? code }));
        }
        string json = JsonSerializer.Serialize(new { success = error is null, requestId, data, error = problem });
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
    public long MaxSourceBytes { get; }
    readonly System.Collections.Concurrent.ConcurrentDictionary<string, byte> internalPaths = new(StringComparer.OrdinalIgnoreCase);
    public FilePolicy(IEnumerable<string> roots) : this(false, roots, []) { }
    public FilePolicy(bool localAccess, IEnumerable<string> allow, IEnumerable<string> deny, long maxSourceBytes = Contract.DefaultMaxSourceBytes)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxSourceBytes);
        MaxSourceBytes = maxSourceBytes;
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
        return new SourceLease(path, expectedRevision, MaxSourceBytes);
    }
    public SourceLease OpenSource(string path, string? expectedRevision = null)
    {
        path = Authorize(path);
        if (Path.GetExtension(path).ToLowerInvariant() is not (".xlsx" or ".docx")) throw Contract.UnsupportedFormat(path, ".xlsx and .docx");
        return new SourceLease(path, expectedRevision, MaxSourceBytes);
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
    public static FileStream OpenRead(string path)
    {
        var h = CreateFile(LongPath.Win32(path), 0x80000000, 1, IntPtr.Zero, 3, 0x00200000, IntPtr.Zero);
        if (h.IsInvalid)
        {
            int error = Marshal.GetLastWin32Error(); h.Dispose();
            if (error is 2 or 3) throw new FileNotFoundException("Source file missing");
            if (error == 5) throw new UnauthorizedAccessException();
            throw new IOException("Source cannot be locked");
        }
        try
        {
            if (!GetFileInformationByHandle(h, out var info)) throw new IOException("Cannot inspect source");
            if ((info.Attributes & 0x400) != 0) throw new FoliraException("reparse_point", "Reparse source files are refused.", "Use a regular saved file.");
            if ((info.Attributes & (0x1000 | 0x40000 | 0x400000)) != 0) throw new FoliraException("offline_file", "Offline or recall-on-access source is unsupported.", "Use a regular locally available file outside cloud reparse directories.");
            return new FileStream(h, FileAccess.Read);
        }
        catch { h.Dispose(); throw; }
    }
    internal static string Fingerprint(FileStream stream) { if (!GetFileInformationByHandle(stream.SafeFileHandle, out var info)) throw new IOException("Cannot validate held handle"); return $"{info.Volume}:{info.IndexHigh}:{info.IndexLow}:{info.SizeHigh}:{info.SizeLow}:{info.Write.dwHighDateTime}:{info.Write.dwLowDateTime}:{info.Attributes}"; }
    public void Dispose() { foreach (var h in handles) h.Dispose(); }
}

public sealed class SourceLease : IDisposable
{
    readonly PathGuard guard;
    readonly string heldFingerprint;
    internal static long HashPasses;
    public FileStream Stream { get; }
    public string Path { get; }
    public string Revision { get; }
    public SourceLease(string path, string? expected, long maxSourceBytes = Contract.DefaultMaxSourceBytes)
    {
        Path = path;
        guard = PathGuard.Open(path, false);
        try
        {
            Stream = PathGuard.OpenRead(path);
            Contract.CheckSourceSize(Stream.Length, maxSourceBytes);
            Interlocked.Increment(ref HashPasses);
            Revision = "sha256:" + Convert.ToHexString(SHA256.HashData(Stream)).ToLowerInvariant();
            CallTrace.Note(path, Revision, Stream.Length);
            heldFingerprint = PathGuard.Fingerprint(Stream);
            Stream.Position = 0;
            if (expected is not null && expected != Revision) throw new FoliraException("stale_revision", "The document revision changed.", "Read the current document and use its returned revision.");
        }
        catch { Stream?.Dispose(); guard.Dispose(); throw; }
    }
    public void ValidateHeldHandle() { if (PathGuard.Fingerprint(Stream) != heldFingerprint) throw new FoliraException("source_changed", "Held source identity/version changed.", "Close the read session and inspect the saved file again."); }
    public void Verify()
    {
        Stream.Position = 0;
        Interlocked.Increment(ref HashPasses);
        if (Revision != "sha256:" + Convert.ToHexString(SHA256.HashData(Stream)).ToLowerInvariant()) throw new FoliraException("source_changed", "The source changed during processing.", "Retry with the current saved revision.");
        Stream.Position = 0;
    }
    public void Dispose() { Stream.Dispose(); guard.Dispose(); }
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
            foreach (string name in new[] { "page-0.png", "page-1.png", "page-2.png", "page-3.png", "page-4.png", "page-5.png", "page-6.png", "page-7.png", "source.pdf", "preview.pdf", "preview.png", "working.xlsx", "working.docx", "source.xlsx", "source.docx", "calculated.xlsx", "working-" + Id + ".xlsx" }) File.Delete(Path.Combine(DirectoryPath, name));
            directoryGuard.Dispose();
            System.IO.Directory.Delete(DirectoryPath, false);
            if (internalCache) policy.UnregisterInternal(DirectoryPath);
        }
        catch { Console.Error.WriteLine("{\"level\":\"warning\",\"code\":\"artifact_cleanup_failed\"}"); }
        directoryGuard.Dispose();
        guard.Dispose();
    }
}
