using System.Globalization;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Folira;

// How much history is kept. The latest version of a file stays longest: after months without
// opening a file, it is what "what changed since then" needs.
public sealed record HistoryLimits(int VersionsPerFile = 10, int EarlierDays = 30, int LatestDays = 180, long TotalBytes = 50_000_000);

public sealed record HistoryEntry(string File, string Path, string Revision, DateTime ReadUtc, DateTime LastReadUtc);

// Earlier versions of the workbooks Folira read, for workbook_changes. Off until the user turns
// it on (folira.exe history on), because it keeps document contents: the values, fills and hidden
// rows of each version (WorkbookVersion), never the file or its pictures. Everything stays in one
// local directory, encrypted with the Windows account (DPAPI), so another account cannot read it.
//
// <directory>/enabled            present while history is on
// <directory>/<path hash>/<time>-<revision>.fwh   one version; its last write time is its last read
//
// Expired versions are deleted when a server starts and whenever a version is added; no process
// runs for it. Only files with these names are ever deleted, and never through a link.
public sealed class WorkbookHistory(string directory, HistoryLimits? limits = null, Func<DateTime>? clock = null)
{
    public const string DirectoryVariable = "FOLIRA_HISTORY_DIR";
    const string Marker = "enabled", Extension = ".fwh";
    const long MaxEntryBytes = 8_000_000, MaxExpandedBytes = 400_000_000;
    static readonly Regex FileName = new("^([0-9]{8}T[0-9]{9}Z)-([0-9a-f]{16})\\.fwh$", RegexOptions.CultureInvariant);
    static readonly Regex FolderName = new("^[0-9a-f]{32}$", RegexOptions.CultureInvariant);
    // A re-read refreshes the last read time at most this often.
    static readonly TimeSpan TouchInterval = TimeSpan.FromMinutes(10);

    readonly HistoryLimits limits = limits ?? new();
    readonly Func<DateTime> clock = clock ?? (() => DateTime.UtcNow);
    // Revisions this process already handled, with the time of the last touch; also those too large to keep.
    readonly Dictionary<string, DateTime> handled = new(StringComparer.Ordinal);
    readonly object gate = new();
    long failures;

    public string Directory { get; } = directory;
    public HistoryLimits Limits => limits;
    public bool Enabled => File.Exists(System.IO.Path.Combine(Directory, Marker));
    internal long Failures => Interlocked.Read(ref failures);

    public static string ResolveDirectory(string? explicitDirectory = null)
    {
        string? chosen = explicitDirectory ?? Environment.GetEnvironmentVariable(DirectoryVariable);
        return string.IsNullOrWhiteSpace(chosen)
            ? System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Folira", "history")
            : FilePolicy.Canonical(chosen);
    }

    // For a server: a broken directory setting turns history off instead of stopping the server.
    public static WorkbookHistory? ForServer()
    {
        try
        {
            var history = new WorkbookHistory(ResolveDirectory());
            history.Prune();
            return history;
        }
        catch { return null; }
    }

    public void TurnOn()
    {
        System.IO.Directory.CreateDirectory(Directory);
        RequirePlain(new DirectoryInfo(Directory));
        File.WriteAllText(System.IO.Path.Combine(Directory, Marker), "");
    }

    public void TurnOff() => File.Delete(System.IO.Path.Combine(Directory, Marker));

    static void RequirePlain(FileSystemInfo info)
    {
        if ((info.Attributes & FileAttributes.ReparsePoint) != 0) throw new IOException("The history directory is a link");
    }

    static string FolderOf(string path) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(path.ToUpperInvariant())))[..32].ToLowerInvariant();

    static string Hash(string revision) => revision[(revision.IndexOf(':') + 1)..];

    // The versions of one file, oldest first by the time they were first read.
    List<FileInfo> Files(string folder)
    {
        var info = new DirectoryInfo(System.IO.Path.Combine(Directory, folder));
        if (!info.Exists || (info.Attributes & FileAttributes.ReparsePoint) != 0) return [];
        return info.EnumerateFiles("*" + Extension).Where(f => FileName.IsMatch(f.Name) && (f.Attributes & FileAttributes.ReparsePoint) == 0).OrderBy(f => f.Name, StringComparer.Ordinal).ToList();
    }

    IEnumerable<string> Folders()
    {
        var info = new DirectoryInfo(Directory);
        return !info.Exists || (info.Attributes & FileAttributes.ReparsePoint) != 0 ? []
            : info.EnumerateDirectories().Where(d => FolderName.IsMatch(d.Name) && (d.Attributes & FileAttributes.ReparsePoint) == 0).Select(d => d.Name).ToArray();
    }

    // Keeps the version just read, or refreshes its last read time. build runs only for a version
    // that is not stored yet. Never throws: a read does not fail because of its history.
    public void Remember(string path, string revision, Func<WorkbookVersion> build)
    {
        try
        {
            if (!Enabled) return;
            string id = path.ToUpperInvariant() + "|" + revision;
            DateTime now = clock();
            lock (gate)
            {
                if (handled.TryGetValue(id, out var last) && now - last < TouchInterval) return;
                if (handled.Count > 1000) handled.Clear();
                var latest = Files(FolderOf(path)).LastOrDefault();
                if (latest is not null && FileName.Match(latest.Name).Groups[2].Value == Hash(revision)[..16])
                {
                    File.SetLastWriteTimeUtc(latest.FullName, now);
                    handled[id] = now;
                    return;
                }
                var version = build();
                // Noted before storing, so a version that cannot be stored is not built at every read.
                handled[id] = now;
                Store(path, revision, version, now);
                Prune();
            }
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            Interlocked.Increment(ref failures);
            lock (gate) handled[path.ToUpperInvariant() + "|" + revision] = clock();
        }
    }

    void Store(string path, string revision, WorkbookVersion version, DateTime now)
    {
        using var content = new MemoryStream();
        using (var zip = new GZipStream(content, CompressionLevel.Optimal, leaveOpen: true))
        {
            using var writer = new BinaryWriter(zip, Encoding.UTF8, leaveOpen: true);
            writer.Write(path);
            writer.Write(revision);
            writer.Flush();
            version.Write(zip);
        }
        if (content.Length > MaxEntryBytes) return;
        byte[] sealedBytes = Dpapi.Protect(content.ToArray());
        var folder = System.IO.Directory.CreateDirectory(System.IO.Path.Combine(Directory, FolderOf(path)));
        RequirePlain(folder);
        string name = now.ToString("yyyyMMdd'T'HHmmssfff'Z'", CultureInfo.InvariantCulture) + "-" + Hash(revision)[..16] + Extension;
        string target = System.IO.Path.Combine(folder.FullName, name), temporary = System.IO.Path.Combine(folder.FullName, Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            File.WriteAllBytes(temporary, sealedBytes);
            File.SetLastWriteTimeUtc(temporary, now);
            // Another server may have stored the same version in the same millisecond.
            if (!File.Exists(target)) File.Move(temporary, target);
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }

    (string Path, string Revision, WorkbookVersion? Version)? Open(FileInfo file, bool contents)
    {
        try
        {
            if (file.Length > MaxEntryBytes * 2) return null;
            using var bytes = new MemoryStream(Dpapi.Unprotect(File.ReadAllBytes(file.FullName)));
            using var zip = new BoundedStream(new GZipStream(bytes, CompressionMode.Decompress), MaxExpandedBytes);
            using var reader = new BinaryReader(zip, Encoding.UTF8, leaveOpen: true);
            string path = reader.ReadString(), revision = reader.ReadString();
            return (path, revision, contents ? WorkbookVersion.Read(zip) : null);
        }
        // Written by another Windows account or a newer Folira, damaged, or deleted meanwhile.
        catch (Exception e) when (e is IOException or CryptographicException or InvalidDataException or UnauthorizedAccessException or FormatException) { return null; }
    }

    HistoryEntry? Entry(FileInfo file) => Open(file, false) is { } head
        ? new(file.FullName, head.Path, head.Revision, DateTime.ParseExact(FileName.Match(file.Name).Groups[1].Value, "yyyyMMdd'T'HHmmssfff'Z'", CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal), file.LastWriteTimeUtc)
        : null;

    public List<HistoryEntry> Versions(string path)
        => Files(FolderOf(path)).Select(Entry).OfType<HistoryEntry>().Where(e => e.Path.Equals(path, StringComparison.OrdinalIgnoreCase)).ToList();

    public WorkbookVersion Load(HistoryEntry entry) => Open(new FileInfo(entry.File), true)?.Version
        ?? throw new FoliraException("history_unavailable", "The earlier version was deleted from the history or cannot be read.", "Repeat the call without since to compare with another stored version.");

    // The version to compare with: the last one that differs from the current file; with since, the
    // one of that revision, or the last one first read on or before that local date (the earliest
    // stored one when all are later).
    public static HistoryEntry? Choose(IReadOnlyList<HistoryEntry> versions, string current, string? since)
    {
        var earlier = versions.Where(v => v.Revision != current).ToList();
        if (since is null) return earlier.LastOrDefault();
        if (DateOnly.TryParseExact(since, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
            return earlier.LastOrDefault(v => DateOnly.FromDateTime(v.ReadUtc.ToLocalTime()) <= date) ?? earlier.FirstOrDefault();
        string hash = Hash(since.Trim().ToLowerInvariant());
        if (hash.Length < 8 || !hash.All(char.IsAsciiHexDigitLower))
            throw new InputException("since must be a date yyyy-MM-dd or a revision from versions.");
        return earlier.LastOrDefault(v => Hash(v.Revision).StartsWith(hash, StringComparison.Ordinal))
            ?? throw new InputException("since names no stored earlier version of this file.", "Use a revision from versions, a date, or omit since.");
    }

    // Deletes what the limits no longer keep; see HistoryLimits.
    public int Prune()
    {
        DateTime now = clock();
        int deleted = 0;
        var kept = new List<FileInfo>();
        void Delete(FileInfo file)
        {
            try { file.Delete(); deleted++; }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException) { Interlocked.Increment(ref failures); }
        }
        foreach (string folder in Folders())
        {
            var files = Files(folder);
            for (int i = 0; i < files.Count; i++)
            {
                bool latest = i == files.Count - 1;
                if (files.Count - i > limits.VersionsPerFile || now - files[i].LastWriteTimeUtc > TimeSpan.FromDays(latest ? limits.LatestDays : limits.EarlierDays)) Delete(files[i]);
                else kept.Add(files[i]);
            }
        }
        long total = kept.Sum(f => f.Length);
        foreach (var file in kept.OrderBy(f => f.LastWriteTimeUtc))
        {
            if (total <= limits.TotalBytes) break;
            total -= file.Length;
            Delete(file);
        }
        if (deleted > 0) RemoveEmptyFolders();
        return deleted;
    }

    void RemoveEmptyFolders()
    {
        foreach (string folder in Folders())
            try
            {
                string path = System.IO.Path.Combine(Directory, folder);
                if (!System.IO.Directory.EnumerateFileSystemEntries(path).Any()) System.IO.Directory.Delete(path);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
    }

    // path null: every stored version. Documents are never touched.
    public (int Deleted, int Failed) Clear(string? path)
    {
        int deleted = 0, failed = 0;
        lock (gate)
        {
            handled.Clear();
            foreach (var file in (path is null ? Folders() : [FolderOf(path)]).SelectMany(Files).ToArray())
                try { file.Delete(); deleted++; }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException) { failed++; }
            RemoveEmptyFolders();
        }
        return (deleted, failed);
    }

    public object Status()
    {
        var files = Folders().SelectMany(Files).ToArray();
        var entries = files.Select(Entry).ToArray();
        return new
        {
            state = Enabled ? "on" : "off",
            directory = Directory,
            versions = files.Length,
            bytes = files.Sum(f => f.Length),
            unreadable = entries.Count(e => e is null),
            limits = new { limits.VersionsPerFile, limits.EarlierDays, limits.LatestDays, limits.TotalBytes },
            files = entries.OfType<HistoryEntry>().GroupBy(e => e.Path, StringComparer.OrdinalIgnoreCase)
                .Select(g => new { path = g.Last().Path, versions = g.Count(), firstRead = Local(g.Min(e => e.ReadUtc)), lastRead = Local(g.Max(e => e.LastReadUtc)) })
                .OrderByDescending(f => f.lastRead, StringComparer.Ordinal).ToArray(),
        };
    }

    public static string Local(DateTime utc) => utc.ToLocalTime().ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);

    // Stops a damaged entry from expanding without end.
    sealed class BoundedStream(Stream inner, long max) : Stream
    {
        long read;
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => read; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count)
        {
            int n = inner.Read(buffer, offset, count);
            return (read += n) <= max ? n : throw new InvalidDataException("History entry bound");
        }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) { if (disposing) inner.Dispose(); base.Dispose(disposing); }
    }
}

// Windows data protection for the current user account, without a prompt.
static class Dpapi
{
    [StructLayout(LayoutKind.Sequential)]
    struct Blob { public int Length; public IntPtr Data; }

    const int NoPrompt = 1;

    [DllImport("crypt32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CryptProtectData(ref Blob input, string? description, IntPtr entropy, IntPtr reserved, IntPtr prompt, int flags, out Blob output);

    [DllImport("crypt32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CryptUnprotectData(ref Blob input, IntPtr description, IntPtr entropy, IntPtr reserved, IntPtr prompt, int flags, out Blob output);

    [DllImport("kernel32.dll")]
    static extern IntPtr LocalFree(IntPtr memory);

    public static byte[] Protect(byte[] data) => Run(data, true);
    public static byte[] Unprotect(byte[] data) => Run(data, false);

    static byte[] Run(byte[] data, bool protect)
    {
        var pinned = GCHandle.Alloc(data, GCHandleType.Pinned);
        try
        {
            var input = new Blob { Length = data.Length, Data = pinned.AddrOfPinnedObject() };
            if (!(protect ? CryptProtectData(ref input, null, 0, 0, 0, NoPrompt, out var output) : CryptUnprotectData(ref input, 0, 0, 0, 0, NoPrompt, out output)))
                throw new CryptographicException(Marshal.GetLastWin32Error());
            try
            {
                byte[] result = new byte[output.Length];
                Marshal.Copy(output.Data, result, 0, result.Length);
                return result;
            }
            finally { LocalFree(output.Data); }
        }
        finally { pinned.Free(); }
    }
}

// folira.exe history: the user's switch for the history, and what is stored.
public static class HistoryCli
{
    const string Usage = "Expected history on|off|status [--dir <directory>] | history clear [<workbook>] --yes [--dir <directory>]";

    public static int Run(string[] args)
    {
        string? command = args.FirstOrDefault(), directory = null, path = null;
        bool yes = false;
        for (int i = 1; i < args.Length; i++)
        {
            if (args[i] == "--dir" && directory is null && i + 1 < args.Length) directory = args[++i];
            else if (args[i] == "--yes" && !yes) yes = true;
            else if (command == "clear" && path is null && !args[i].StartsWith("--", StringComparison.Ordinal)) path = FilePolicy.Canonical(Path.GetFullPath(args[i]));
            else throw UsageError();
        }
        var history = new WorkbookHistory(WorkbookHistory.ResolveDirectory(directory));
        void Print(object value) => Console.WriteLine(JsonSerializer.Serialize(value, Output));
        switch (command)
        {
            case "on" when !yes:
                history.TurnOn();
                history.Prune();
                Print(new { state = "on", directory = history.Directory, note = "Folira now keeps the values, fills and hidden rows of each workbook version it reads, on this computer only and encrypted for this Windows account. Running servers start keeping versions at once; the tool workbook_changes appears after the client is restarted." });
                return 0;
            case "off" when !yes:
                history.TurnOff();
                Print(new { state = "off", directory = history.Directory, note = "No new versions are kept. Stored ones expire as before; delete them now with: folira.exe history clear --yes" });
                return 0;
            case "status" when !yes:
                Print(history.Status());
                return 0;
            case "clear":
                if (!yes) throw new FoliraException("confirmation_required", path is null ? "history clear deletes every stored version of every workbook. The workbooks themselves are not touched." : "history clear deletes the stored versions of this workbook. The workbook itself is not touched.", "Repeat the command with --yes to confirm.");
                var (deleted, failed) = history.Clear(path);
                Print(new { directory = history.Directory, workbook = path, deleted, failed });
                return failed > 0 ? 1 : 0;
            default: throw UsageError();
        }
    }

    static readonly JsonSerializerOptions Output = new() { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping, DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull };

    static FoliraException UsageError() => new("invalid_arguments", Usage, "Run folira.exe history status to see what is stored.");
}
