using System.ComponentModel.DataAnnotations;
using ModelContextProtocol;
using System.ComponentModel;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Win32.SafeHandles;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// Lower-case property names are intentional: the MCP input schema and JSON agree.
public record CellStyle(string? numberFormat = null, string? font = null, double? fontSize = null, bool? bold = null, string? fontColor = null, string? fill = null, [property: AllowedValues("none", "thin", "medium")] string? border = null, [property: AllowedValues("left", "center", "right", "general")] string? horizontal = null, bool? wrap = null);
public record CellInput(string address, string? text = null, double? number = null, bool? boolean = null, string? formula = null, CellStyle? style = null, bool clear = false);
public record ColumnInput(int column, double width);
public record RowInput(int row, double height);
public record TableInput(string name, string range);
public record SheetInput(string name, CellInput[] cells, ColumnInput[]? columns = null, int freezeRows = 0, int freezeColumns = 0, TableInput[]? tables = null,
    ValidationInput[]? validations = null, ConditionalFormatInput[]? conditionalFormats = null, HyperlinkInput[]? hyperlinks = null, RowInput[]? rows = null);
public record WorkbookInput(SheetInput[] sheets, [property: StylePresets] string preset = "report");
public record WordBlock([property: AllowedValues("title", "heading", "paragraph", "bullet", "numbered", "table", "image")] string type, string? text = null, int level = 1, string[][]? rows = null, string? imagePath = null, string? expectedImageRevision = null, double widthInches = 4, double heightInches = 3, WordRun[]? runs = null);
public record WordInput(WordBlock[] blocks, [property: StylePresets] string preset = "report", double? marginInches = null, string? header = null, string? footer = null, bool? pageNumbers = null);
// action: replace (default) | delete | insertBefore | insertAfter; insertions use blocks.
public record WordEdit(string locator, WordBlock? replacement = null, [property: WordEditActions] string action = "replace", WordBlock[]? blocks = null);

public sealed class WriteRecoveryException(string state, string output, string? checkpoint, string? stage, string? expectedPreviousRevision, string? preparedOutputRevision, Exception cause)
    : Exception("Document publication did not complete; inspect recovery paths.", cause)
{
    public object Recovery => new { state, outputPath = output, checkpointPath = checkpoint, stagedPath = stage, expectedPreviousRevision, preparedOutputRevision, instruction = "Inspect hashes before retrying. Checkpoint contains the previous file; restore only to an absent destination or use a new explicit output path. No automatic rollback or deletion is attempted." };
}

// Holds DELETE plus read access with zero sharing, so hash and rename concern the same
// file identity. There is deliberately no unlock/hash/path-replace sequence.
internal sealed class RevisionTarget : IDisposable
{
    readonly FileStream stream;
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFileInformationByHandle(SafeFileHandle handle, int type, IntPtr information, uint size);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetFileInformationByHandle(SafeFileHandle handle, out Info information);
    [StructLayout(LayoutKind.Sequential)]
    struct Info { public uint Attributes; public System.Runtime.InteropServices.ComTypes.FILETIME Created, Accessed, Written; public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow; }
    public RevisionTarget(string path, string expected, long maxSourceBytes) : this(path, expected, stream => Contract.CheckSourceSize(stream.Length, maxSourceBytes)) { }
    // The same-copy source: up to the configured limit, or larger once the user approved it.
    public RevisionTarget(string path, string expected, FilePolicy policy) : this(path, expected, stream => policy.LargeFiles.Check(path, stream, SourceUse.Process)) { }
    RevisionTarget(string path, string expected, Action<FileStream> checkSize)
    {
        var handle = CreateFile(LongPath.Win32(path), 0x80010000, 0, IntPtr.Zero, 3, 0x00200000, IntPtr.Zero);
        if (handle.IsInvalid) { handle.Dispose(); throw new IOException("Cannot exclusively lock revision target"); }
        try
        {
            if (!GetFileInformationByHandle(handle, out var info) || (info.Attributes & 0x410) != 0) throw new FoliraException("reparse_point", "Revision target must be a regular file.", "Choose a regular saved working copy.");
            stream = new FileStream(handle, FileAccess.Read);
            checkSize(stream);
            string revision = "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
            if (revision != expected) throw new FoliraException("stale_revision", "Working copy changed before publication.", "Read the current file and use its revision.");
        }
        catch { handle.Dispose(); throw; }
    }
    public void Checkpoint(string destination)
    {
        byte[] name = Encoding.Unicode.GetBytes(LongPath.Win32(destination));
        int rootOffset = IntPtr.Size == 8 ? 8 : 4, lengthOffset = rootOffset + IntPtr.Size, nameOffset = lengthOffset + 4;
        IntPtr buffer = Marshal.AllocHGlobal(nameOffset + name.Length + 2);
        try
        {
            for (int i = 0; i < nameOffset + name.Length + 2; i++) Marshal.WriteByte(buffer, i, 0);
            Marshal.WriteInt32(buffer, lengthOffset, name.Length);
            Marshal.Copy(name, 0, buffer + nameOffset, name.Length);
            if (!SetFileInformationByHandle(stream.SafeFileHandle, 3, buffer, (uint)(nameOffset + name.Length + 2))) throw new IOException("Handle-bound checkpoint rename failed", new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error()));
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }
    public void Dispose() => stream.Dispose();
}

public sealed class DocumentWrites(FilePolicy policy, NativeExcel native) : IDisposable
{
    readonly SemaphoreSlim lane = new(1, 1);
    volatile bool disposed;
    internal Action<string, string>? AfterCheckpoint { get; set; }
    internal Action<string>? BeforeCommit { get; set; }
    static void RevisionRequired(string? revision) { if (string.IsNullOrEmpty(revision)) throw new InputException("expectedRevision is required; pass the revision returned when the source was read."); }
    public async Task<object> Write(string outputPath, string extension, string? sourcePath, string? expectedRevision, bool overwrite, CancellationToken ct, Func<string?, string, Task> build)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        string destination = policy.Authorize(outputPath);
        await lane.WaitAsync(ct);
        ArtifactLease? artifacts = null;
        string? checkpoint = null, staged = null, sourceRevision = null, preparedRevision = null;
        bool checkpointed = false, committed = false;
        try
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            ReadingPackage.Kind(destination, extension);
            string? source = sourcePath is null ? null : policy.Authorize(sourcePath);
            bool same = source is not null && source.Equals(destination, StringComparison.OrdinalIgnoreCase);
            if (source is not null) { ReadingPackage.Kind(source, extension); RevisionRequired(expectedRevision); }
            if (same && !overwrite) throw new FoliraException("overwrite_required", "Same-copy revision requires overwrite=true.", "Set overwrite=true and expectedRevision, or provide a distinct outputPath.");
            if (overwrite && !same) throw new InputException("overwrite is allowed only when outputPath is the source path itself (a revision-checked same-copy edit).");
            using var parent = PathGuard.Open(Path.GetDirectoryName(destination)!, true);
            if (!same && File.Exists(destination)) throw new FoliraException("output_exists", "Output exists; publication never replaces an unrelated file.", "Choose a new output path.");
            artifacts = new ArtifactLease(policy, Path.GetDirectoryName(destination));
            staged = Path.Combine(artifacts.DirectoryPath, "working" + extension);
            using (var lease = source is null ? null : policy.OpenSource(source, expectedRevision))
            {
                sourceRevision = lease?.Revision;
                if (same && lease?.OpenElsewhere == true)
                    throw new FoliraException("file_busy", "The file is open in another program, so it cannot be replaced in place.", "Save and close it there and retry, or write the result to a different outputPath.");
                string? snapshot = null;
                if (lease is not null)
                {
                    snapshot = Path.Combine(artifacts.DirectoryPath, "source" + extension);
                    using (var copy = new FileStream(snapshot, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { lease.Stream.CopyTo(copy); copy.Flush(true); }
                }
                await build(snapshot, staged);
                lease?.Verify();
            }
            string revision;
            using (var verify = policy.OpenOwnedSource(staged))
            {
                using var zip = ReadingPackage.Open(staged);
                _ = ReadingPackage.Load(zip, extension == ".xlsx" ? "xl/workbook.xml" : "word/document.xml");
                revision = verify.Revision; preparedRevision = revision;
                verify.Verify();
            }
            ct.ThrowIfCancellationRequested();
            NativeProgress.Report("Publishing the output");
            BeforeCommit?.Invoke(destination);
            ct.ThrowIfCancellationRequested();
            ObjectDisposedException.ThrowIf(disposed, this);
            if (same)
            {
                checkpoint = policy.Authorize(Path.Combine(Path.GetDirectoryName(destination)!, ".folira-checkpoint-" + Guid.NewGuid().ToString("N") + extension));
                using (var held = new RevisionTarget(destination, expectedRevision!, policy))
                {
                    held.Checkpoint(checkpoint);
                    checkpointed = true;
                    AfterCheckpoint?.Invoke(destination, checkpoint);
                    ct.ThrowIfCancellationRequested();
                    ObjectDisposedException.ThrowIf(disposed, this);
                    File.Move(staged, destination, false);
                    committed = true;
                }
                using var old = policy.OpenOwnedSource(checkpoint, expectedRevision);
                old.Verify();
            }
            else { File.Move(staged, destination, false); committed = true; }
            using (var final = policy.OpenOwnedSource(destination, revision)) final.Verify();
            ct.ThrowIfCancellationRequested();
            ObjectDisposedException.ThrowIf(disposed, this);
            // Publication and calculation rules are the same for every write: docs/TOOLS.md.
            var result = new Dictionary<string, object?>();
            if (source is not null) result["source"] = new { revision = sourceRevision };
            result["output"] = new { path = destination, revision };
            if (checkpoint is not null) result["checkpoint"] = new { path = checkpoint, revision = expectedRevision };
            return result;
        }
        catch (Exception e) when (checkpointed || committed)
        {
            if (artifacts is not null) artifacts.Retain = true;
            throw new WriteRecoveryException(committed ? "publication_occurred_but_completion_unconfirmed" : "previous_file_checkpointed_publication_failed", destination, checkpoint, staged, expectedRevision, preparedRevision, e);
        }
        finally { artifacts?.Dispose(); lane.Release(); }
    }
    // Do not dispose the managed gate while a request may release it. No WaitHandle
    // is allocated. Closed-state checks reject queued/new work and preserve recovery
    // reporting if shutdown races the checkpoint/publication boundary.
    public void Dispose() => disposed = true;
    // Returns a note naming other formula results the edit changed, for the caller to report.
    public async Task<string[]> Recalculate(string path, string sheet, CancellationToken ct)
    {
        using (var zip = ReadingPackage.Open(path))
            if (!zip.Entries.Where(e => e.FullName.StartsWith("xl/") && e.FullName.EndsWith(".xml")).Any(e => ReadingPackage.Load(zip, e.FullName).Descendants(ReadingPackage.S + "f").Any())) return [];
        string fresh = Path.Combine(Path.GetDirectoryName(path)!, "calculated.xlsx"), detached = Path.Combine(Path.GetDirectoryName(path)!, "detached.xlsx");
        bool linked;
        using (var zip = ReadingPackage.Open(path)) linked = zip.Entries.Any(e => e.FullName.StartsWith(WorkbookLinks.Folder, StringComparison.OrdinalIgnoreCase));
        // Only the results go back into the staged file, so Excel can calculate a copy whose links
        // lead nowhere; it uses the values the workbook stored for them.
        try
        {
            if (linked)
            {
                File.Copy(path, detached);
                WorkbookLinks.Detach(detached);
            }
            await native.ReadAsync(linked ? detached : path, sheet, "A1", false, null, ct, fresh, detachedLinks: linked);
            var changed = PackageWriter.TransferCalculation(path, fresh);
            return changed.Count == 0 ? [] : ["Recalculated results that changed: " + string.Join(", ", changed.Take(20)) + (changed.Count > 20 ? $" and {changed.Count - 20} more" : "") + "."];
        }
        finally
        {
            // The staging directory is removed only when nothing unknown is left in it. Excel may still
            // hold a copy after a failure; the lease then keeps the directory and reports it.
            foreach (string copy in new[] { fresh, detached })
                try { File.Delete(copy); }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
        }
    }
}

public partial class Tools
{
    readonly object writeGate = new();
    DocumentWrites? writeService;
    bool toolsDisposed;
    internal DocumentWrites Writes { get { lock (writeGate) { ObjectDisposedException.ThrowIf(toolsDisposed, this); return writeService ??= new(policy, nativeExcel); } } }
    async Task<CallToolResult> WriteGuard(Func<Task<object>> action, IProgress<ProgressNotificationValue>? progress = null)
    {
        using var progressScope = NativeProgress.Begin(progress);
        string id = Guid.NewGuid().ToString("N");
        try { return Contract.Result(id, await action()); }
        catch (WriteRecoveryException e) { return Contract.Result(id, new { recovery = e.Recovery }, new FoliraException("write_recovery_required", e.Message, "Inspect recovery paths and revisions before retrying.")); }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "create_working_copy", Title = "Create working copy",
        ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Copy a saved XLSX/DOCX unchanged to a distinct absent outputPath. Requires source expectedRevision; returns both identities. No Office activation or transformation; unknown features preserved byte-for-byte.")]
    public Task<CallToolResult> CreateWorkingCopy(string path, string outputPath, string expectedRevision, CancellationToken cancellationToken = default)
        => WriteGuard(() => Writes.Write(outputPath, Path.GetExtension(path).ToLowerInvariant(), path, expectedRevision, false, cancellationToken, (source, output) => { File.Copy(source!, output, false); return Task.CompletedTask; }));
    [McpServerTool(Name = "create_workbook", Title = "Create workbook",
        ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Create a new XLSX at an absent outputPath from structured sheets: typed cells, formulas, tables, "
        + "styles, column widths, row heights, freeze panes, validations, conditional formats and hyperlinks, with "
        + "plain, report or compact presets. templatePath seeds an existing workbook. Formulas "
        + "need native Excel recalculation and are refused without it. No raw XML.")]
    public Task<CallToolResult> CreateWorkbook(string outputPath, WorkbookInput workbook, string? templatePath = null, string? expectedTemplateRevision = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => WriteGuard(async () => { IReadOnlyList<string> notes = []; var published = await Writes.Write(outputPath, ".xlsx", templatePath, expectedTemplateRevision, false, cancellationToken, async (source, output) => { notes = PackageWriter.Workbook(source, output, workbook, source is not null); await Writes.Recalculate(output, workbook.sheets[0].name, cancellationToken); }); return WithNotes(published, notes); }, progress);
    [McpServerTool(Name = "edit_workbook", Title = "Edit workbook",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Targeted XLSX cell value/formula/style, column width/row height/freeze/table, data validation, conditional format and hyperlink changes; other content (Excel-saved charts, formats, names) is carried unchanged. expectedRevision+outputPath required; same-copy needs overwrite=true and keeps a checkpoint. Formulas require native recalculation.")]
    public Task<CallToolResult> EditWorkbook(string path, string outputPath, string expectedRevision, WorkbookInput changes, bool overwrite = false, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => WriteGuard(async () => { IReadOnlyList<string> notes = []; var published = await Writes.Write(outputPath, ".xlsx", path, expectedRevision, overwrite, cancellationToken, async (source, output) => { notes = PackageWriter.Workbook(source, output, changes, true); notes = [.. await Writes.Recalculate(output, changes.sheets[0].name, cancellationToken), .. notes]; }); return WithNotes(published, notes); }, progress);
    internal static object WithNotes(object published, IReadOnlyList<string> notes)
    {
        if (notes.Count == 0) return published;
        var result = System.Text.Json.JsonSerializer.SerializeToNode(published)!.AsObject();
        result["notes"] = System.Text.Json.JsonSerializer.SerializeToNode(notes);
        return result;
    }
    [McpServerTool(Name = "create_word", Title = "Create Word document",
        ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Create a DOCX at an absent outputPath from title, heading, paragraph, bullet, numbered, "
        + "table and PNG/JPEG image blocks, with margins, header, footer, page numbers and plain, report or "
        + "compact presets. Runs support bold, italic, underline and http/https/mailto hyperlinks. "
        + "templatePath appends to an existing document. Images need a SHA-256 revision.")]
    public Task<CallToolResult> CreateWord(string outputPath, WordInput document, string? templatePath = null, string? expectedTemplateRevision = null, CancellationToken cancellationToken = default)
        => WriteGuard(() => Writes.Write(outputPath, ".docx", templatePath, expectedTemplateRevision, false, cancellationToken, (source, output) => { PackageWriter.Word(policy, source, output, document, null); return Task.CompletedTask; }));
    [McpServerTool(Name = "edit_word", Title = "Edit Word document",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Edit DOCX body blocks by read locator, including table cells (.../row/R/cell/C replaces a whole cell). action replace (default), delete, insertBefore/insertAfter (blocks); locators address the source revision. expectedRevision+outputPath required; overwrite=true keeps a checkpoint. Untargeted content preserved; unsafe targets refused.")]
    public Task<CallToolResult> EditWord(string path, string outputPath, string expectedRevision, WordEdit[] edits, bool overwrite = false, CancellationToken cancellationToken = default)
        => WriteGuard(() => Writes.Write(outputPath, ".docx", path, expectedRevision, overwrite, cancellationToken, (source, output) => { PackageWriter.Word(policy, source, output, null, edits); return Task.CompletedTask; }));
}



