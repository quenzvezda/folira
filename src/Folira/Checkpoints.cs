using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// The name is the only marker: it shows that a file is named like a Folira checkpoint,
// not that Folira created it or that its bytes are a previous revision.
internal static partial class CheckpointName
{
    public const string Pattern = ".folira-checkpoint-<32 lowercase hex>.xlsx|.docx";

    [GeneratedRegex(@"^\.folira-checkpoint-[0-9a-f]{32}\.(?:xlsx|docx)$", RegexOptions.CultureInvariant)]
    private static partial Regex Exact();

    public static bool IsMatch(string fileName) => Exact().IsMatch(fileName);

    public static string Require(FilePolicy policy, string path)
    {
        string authorized = policy.Authorize(path);
        if (!IsMatch(Path.GetFileName(authorized)))
        {
            throw new FoliraException(
                "not_checkpoint",
                "Only files named " + Pattern + " are accepted; the name does not prove Folira created the file.",
                "Use a path returned by list_checkpoints, or manage other files outside Folira.");
        }
        return authorized;
    }
}

// Opens one checkpoint with DELETE plus read access and no sharing. The hash, the
// regular-file check and the deletion all apply to this handle, so a file swapped in
// under the same name after hashing cannot be deleted by this request.
internal sealed class CheckpointDeletion : IDisposable
{
    const uint DeleteAccess = 0x00010000, GenericRead = 0x80000000, OpenExisting = 3;
    const uint OpenReparsePoint = 0x00200000;
    const uint OfflineAttributes = 0x1000 | 0x40000 | 0x400000;
    const int FileDispositionInfo = 4, FileDispositionInfoEx = 21;
    const uint DispositionDelete = 0x1, DispositionPosixSemantics = 0x2;

    readonly FileStream stream;

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetFileInformationByHandle(SafeFileHandle handle, out Info information);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFileInformationByHandle(SafeFileHandle handle, int type, ref uint information, uint size);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFileInformationByHandle(SafeFileHandle handle, int type, ref byte information, uint size);

    [StructLayout(LayoutKind.Sequential)]
    struct Info
    {
        public uint Attributes;
        public System.Runtime.InteropServices.ComTypes.FILETIME Created, Accessed, Written;
        public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }

    public string Revision { get; }
    public long Bytes { get; }
    public uint Links { get; }
    public string Method { get; private set; } = "";

    public CheckpointDeletion(string path, string expectedRevision, long maxSourceBytes)
    {
        var handle = CreateFile(LongPath.Win32(path), DeleteAccess | GenericRead, 0, IntPtr.Zero, OpenExisting, OpenReparsePoint, IntPtr.Zero);
        if (handle.IsInvalid)
        {
            int error = Marshal.GetLastWin32Error();
            handle.Dispose();
            if (error is 2 or 3) throw new FileNotFoundException("Checkpoint missing");
            if (error == 5) throw new UnauthorizedAccessException();
            throw new IOException("Checkpoint cannot be opened exclusively", new Win32Exception(error));
        }
        try
        {
            if (!GetFileInformationByHandle(handle, out var info)) throw new IOException("Cannot inspect checkpoint");
            RequireRegular((FileAttributes)info.Attributes);
            if ((info.Attributes & OfflineAttributes) != 0)
                throw new FoliraException("offline_file", "Offline or recall-on-access checkpoints are not hashed or deleted.", "Make the file locally available or remove it outside Folira.");
            Links = info.Links;
            stream = new FileStream(handle, FileAccess.Read);
            Bytes = stream.Length;
            Contract.CheckSourceSize(Bytes, maxSourceBytes);
            Revision = "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
            if (Revision != expectedRevision)
                throw new FoliraException("stale_revision", "The checkpoint revision differs from expectedRevision.", "List checkpoints again and confirm the current revision before deleting.");
        }
        catch { stream?.Dispose(); handle.Dispose(); throw; }
    }

    internal static void RequireRegular(FileAttributes attributes)
    {
        if ((attributes & FileAttributes.ReparsePoint) != 0)
            throw new FoliraException("reparse_point", "Checkpoint links, junctions and other reparse points are refused.", "Choose a regular checkpoint file; remove links outside Folira.");
        if ((attributes & FileAttributes.Directory) != 0)
            throw new FoliraException("not_regular_file", "A directory named like a checkpoint is not a checkpoint.", "Choose a regular checkpoint file.");
    }

    // POSIX semantics remove the name when this handle closes; the classic disposition
    // is the fallback for volumes that do not support it.
    public void MarkForDeletion()
    {
        uint flags = DispositionDelete | DispositionPosixSemantics;
        if (SetFileInformationByHandle(stream.SafeFileHandle, FileDispositionInfoEx, ref flags, sizeof(uint)))
        {
            Method = "posix-delete-disposition";
            return;
        }
        byte delete = 1;
        if (!SetFileInformationByHandle(stream.SafeFileHandle, FileDispositionInfo, ref delete, 1))
        {
            int error = Marshal.GetLastWin32Error();
            // The read-only attribute is honored as a deliberate user protection.
            if (error == 5)
                throw new FoliraException("delete_refused", "The file system refused deletion; the checkpoint may be read-only.", "Clear the read-only attribute outside Folira only if you intend to delete it.");
            throw new IOException("Checkpoint deletion was not accepted", new Win32Exception(error));
        }
        Method = "delete-disposition";
    }

    public void Dispose() => stream.Dispose();
}

public partial class Tools
{
    const int MaxListedCheckpoints = 50, MaxScannedCheckpoints = 10_000;
    const long MaxListedCheckpointBytes = 1_000_000_000;

    [McpServerTool(Name = "list_checkpoints", Title = "List checkpoints",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("List files named .folira-checkpoint-<32 lowercase hex>.xlsx|.docx in one authorized directory (or a document's directory); not recursive. Returns path, bytes, lastWriteUtc and SHA256 revision, newest first, with offset/maxItems (1-50) and explicit truncation. The name pattern proves only the name, not that Folira created the file.")]
    public CallToolResult ListCheckpoints(string path, int offset = 0, int maxItems = 20, CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N");
        try
        {
            if (offset < 0 || maxItems is < 1 or > MaxListedCheckpoints) throw new InputException("offset must be 0 or more and maxItems 1.." + MaxListedCheckpoints + ".");
            string directory = CheckpointDirectory(path);
            using var guard = PathGuard.Open(directory, true);
            var options = new EnumerationOptions { RecurseSubdirectories = false, AttributesToSkip = 0, IgnoreInaccessible = true, MatchType = MatchType.Simple };
            var candidates = new List<FileSystemInfo>();
            bool countComplete = true;
            int omittedByPolicy = 0;
            foreach (var entry in new DirectoryInfo(directory).EnumerateFileSystemInfos(".folira-checkpoint-*", options))
            {
                if (!CheckpointName.IsMatch(entry.Name)) continue;
                if (candidates.Count == MaxScannedCheckpoints) { countComplete = false; break; }
                if (!Authorized(entry.FullName)) { omittedByPolicy++; continue; }
                candidates.Add(entry);
            }
            var ordered = candidates.OrderByDescending(e => e.LastWriteTimeUtc).ThenBy(e => e.Name, StringComparer.Ordinal).ToList();
            var items = new List<object>();
            long hashedBytes = 0;
            string? reason = null;
            int index = offset;
            for (; index < ordered.Count && items.Count < maxItems; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var (item, bytes) = DescribeCheckpoint(ordered[index], MaxListedCheckpointBytes - hashedBytes, items.Count == 0);
                if (item is null) { reason = "hash_byte_budget"; break; }
                hashedBytes += bytes;
                items.Add(item);
            }
            bool truncated = index < ordered.Count || !countComplete;
            reason ??= index < ordered.Count ? "max_items" : !countComplete ? "scan_limit" : null;
            return Contract.Result(id, new
            {
                directory,
                pattern = CheckpointName.Pattern,
                origin = "name pattern only; not proof that Folira created the file or that it holds a previous revision",
                recursive = false,
                order = "lastWriteUtc descending, then name; offsets are positions in this listing, not a stable continuation",
                offset,
                totalMatching = ordered.Count,
                totalComplete = countComplete,
                omittedByPolicy,
                returned = items.Count,
                truncated,
                truncationReason = truncated ? reason : null,
                nextOffset = index < ordered.Count ? index : (int?)null,
                checkpoints = items,
            });
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }

    [McpServerTool(Name = "restore_checkpoint", Title = "Restore checkpoint",
        ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Copy a checkpoint file (.folira-checkpoint-<32 hex>.xlsx|.docx) to a distinct absent outputPath with the same extension. Requires the checkpoint expectedRevision; uses verified nonoverwrite publication and never replaces an existing file. The checkpoint is retained. The name pattern proves only the name, not that Folira created the file.")]
    public Task<CallToolResult> RestoreCheckpoint(string checkpointPath, string outputPath, string expectedRevision, CancellationToken cancellationToken = default)
        => WriteGuard(async () =>
        {
            string checkpoint = CheckpointName.Require(policy, checkpointPath);
            string extension = Path.GetExtension(checkpoint);
            var result = await Writes.Write(outputPath, extension, checkpoint, expectedRevision, false, cancellationToken, (source, output) =>
            {
                File.Copy(source!, output, false);
                return Task.CompletedTask;
            });
            return new { restore = result, checkpoint = new { path = checkpoint, retention = "retained; restore copies the checkpoint and never moves or deletes it" } };
        });

    [McpServerTool(Name = "delete_checkpoint", Title = "Delete checkpoint",
        ReadOnly = false, Destructive = true, Idempotent = true, OpenWorld = false)]
    [Description("Delete exactly one regular file named .folira-checkpoint-<32 lowercase hex>.xlsx|.docx inside the access policy. Requires its exact path and expectedRevision; the file is hashed and deleted through one exclusive handle. No wildcards, directories, links or bulk deletion. The name pattern proves only the name, not that Folira created the file.")]
    public CallToolResult DeleteCheckpoint(string path, string expectedRevision, CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N");
        try
        {
            if (string.IsNullOrEmpty(expectedRevision)) throw new InputException("expectedRevision is required; pass the revision returned by list_checkpoints or a read.");
            string checkpoint = CheckpointName.Require(policy, path);
            using var guard = PathGuard.Open(checkpoint, false);
            // Attribute precheck gives a clear refusal; the exclusive handle rechecks.
            CheckpointDeletion.RequireRegular(File.GetAttributes(checkpoint));
            cancellationToken.ThrowIfCancellationRequested();
            string revision, method;
            long bytes;
            uint links;
            using (var target = new CheckpointDeletion(checkpoint, expectedRevision, policy.MaxSourceBytes))
            {
                cancellationToken.ThrowIfCancellationRequested();
                target.MarkForDeletion();
                (revision, bytes, links, method) = (target.Revision, target.Bytes, target.Links, target.Method);
            }
            if (Path.Exists(checkpoint))
                throw new FoliraException("delete_unconfirmed", "The checkpoint was marked for deletion, but its name is still present.", "Inspect the path; another process may hold it open or have created a new file there.");
            return Contract.Result(id, new
            {
                deleted = new { path = checkpoint, revision, bytes },
                otherHardLinks = links - 1,
                method = method + " on the exclusive handle that was hashed",
                origin = "name pattern only; not proof that Folira created the file",
            });
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }

    string CheckpointDirectory(string path)
    {
        string authorized = policy.Authorize(path);
        if (Directory.Exists(authorized)) return authorized;
        if (File.Exists(authorized)) return policy.Authorize(Path.GetDirectoryName(authorized)!);
        throw new DirectoryNotFoundException("Checkpoint directory missing");
    }

    bool Authorized(string path)
    {
        try { policy.Authorize(path); return true; }
        catch (FoliraException) { return false; }
    }

    (object? Item, long Bytes) DescribeCheckpoint(FileSystemInfo entry, long remainingBytes, bool first)
    {
        object Status(string status) => new { path = entry.FullName, status };
        if ((entry.Attributes & (FileAttributes.Directory | FileAttributes.ReparsePoint)) != 0) return (Status("not_regular_file"), 0);
        FileStream stream;
        try { stream = PathGuard.OpenRead(entry.FullName); }
        catch (FoliraException e) { return (Status(e.Code), 0); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { return (Status("unavailable"), 0); }
        using (stream)
        {
            long bytes = stream.Length;
            var lastWriteUtc = File.GetLastWriteTimeUtc(stream.SafeFileHandle);
            if (bytes > policy.MaxSourceBytes) return (new { path = entry.FullName, status = "exceeds_source_limit", bytes, lastWriteUtc }, 0);
            if (bytes > remainingBytes && !first) return (null, 0);
            string revision = "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
            return (new { path = entry.FullName, status = "ok", bytes, lastWriteUtc, revision }, bytes);
        }
    }
}
