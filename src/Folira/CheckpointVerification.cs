using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class CheckpointVerification
{
    static void Check(bool value, string label)
    {
        if (!value) throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static JsonElement Data(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true) throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }

    static void Error(CallToolResult result, string code, string label)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        string? actual = result.IsError == true ? doc.RootElement.GetProperty("error").GetProperty("code").GetString() : null;
        Check(actual == code, label + " (" + code + ")");
    }

    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    static string Name(string extension) => ".folira-checkpoint-" + Guid.NewGuid().ToString("N") + extension;

    static WorkbookInput Book(string text) => new([new("Data", [new("A1", text: "Key"), new("A2", text: text)])]);

    static string[] Listed(JsonElement data) =>
        data.GetProperty("checkpoints").EnumerateArray().Select(e => e.GetProperty("path").GetString()!).ToArray();

    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh checkpoint-test directory");
        string root = Path.Combine(directory, "root"), outside = Path.Combine(directory, "outside");
        Directory.CreateDirectory(root);
        Directory.CreateDirectory(outside);
        using var tools = new Tools(new FilePolicy([root]));

        // Real checkpoints from two same-copy revisions; no Office is needed without formulas.
        string working = Path.Combine(root, "working.xlsx");
        string first = Data(await tools.CreateWorkbook(working, Book("ITEM-001"))).GetProperty("output").GetProperty("revision").GetString()!;
        var edit = Data(await tools.EditWorkbook(working, working, first, Book("ITEM-002"), true));
        string checkpointA = edit.GetProperty("checkpoint").GetProperty("path").GetString()!;
        string second = Revision(working);
        edit = Data(await tools.EditWorkbook(working, working, second, Book("ITEM-003"), true));
        string checkpointB = edit.GetProperty("checkpoint").GetProperty("path").GetString()!;
        File.SetLastWriteTimeUtc(checkpointA, DateTime.UtcNow.AddMinutes(-10));
        File.SetLastWriteTimeUtc(checkpointB, DateTime.UtcNow.AddMinutes(-5));
        Check(Revision(checkpointA) == first && Revision(checkpointB) == second, "same-copy revisions leave checkpoints with previous revisions");

        // Decoys: near-miss names, a nested checkpoint and an ordinary document.
        string hex = Guid.NewGuid().ToString("N");
        string[] decoys =
        [
            Path.Combine(root, ".folira-checkpoint-" + hex.ToUpperInvariant() + ".xlsx"),
            Path.Combine(root, ".folira-checkpoint-" + hex[..31] + ".xlsx"),
            Path.Combine(root, ".folira-checkpoint-" + hex + ".xlsx.bak"),
            Path.Combine(root, ".folira-checkpoint-" + hex + ".pdf"),
            Path.Combine(root, "folira-checkpoint-" + hex + ".xlsx"),
        ];
        foreach (string decoy in decoys) File.Copy(working, decoy);
        string nested = Path.Combine(root, "nested");
        Directory.CreateDirectory(nested);
        File.Copy(working, Path.Combine(nested, Name(".xlsx")));
        string wordCheckpoint = Path.Combine(root, Name(".docx"));
        await File.WriteAllBytesAsync(wordCheckpoint, "synthetic checkpoint-named bytes"u8.ToArray());

        var listing = Data(tools.ListCheckpoints(root));
        string[] listed = Listed(listing);
        Check(listed.Length == 3 && listed.Contains(checkpointA) && listed.Contains(checkpointB) && listed.Contains(wordCheckpoint), "listing is non-recursive and limited to exact checkpoint names");
        Check(listing.GetProperty("totalMatching").GetInt32() == 3 && !listing.GetProperty("truncated").GetBoolean(), "complete listing reports no truncation");
        Check(listed[0] == wordCheckpoint && listed[1] == checkpointB && listed[2] == checkpointA, "listing orders newest first");
        var itemA = listing.GetProperty("checkpoints")[2];
        Check(itemA.GetProperty("revision").GetString() == first && itemA.GetProperty("bytes").GetInt64() == new FileInfo(checkpointA).Length, "listed revision and size match the file");
        Check(listing.GetProperty("origin").GetString()!.Contains("not proof"), "listing states that the name does not prove origin");
        Check(Listed(Data(tools.ListCheckpoints(working))).SequenceEqual(listed), "document path lists its directory");

        var page = Data(tools.ListCheckpoints(root, 0, 1));
        Check(page.GetProperty("truncated").GetBoolean() && page.GetProperty("truncationReason").GetString() == "max_items" && page.GetProperty("nextOffset").GetInt32() == 1 && Listed(page).Single() == wordCheckpoint, "bounded listing reports truncation and next offset");
        var last = Data(tools.ListCheckpoints(root, 2, 1));
        Check(!last.GetProperty("truncated").GetBoolean() && Listed(last).Single() == checkpointA, "offset reaches the final checkpoint");
        Error(tools.ListCheckpoints(root, 0, 51), "invalid_input", "listing page size is bounded");
        Error(tools.ListCheckpoints(outside), "out_of_root", "listing outside the root is refused");
        Error(tools.ListCheckpoints(Path.Combine(root, "missing")), "file_not_found", "missing listing directory is reported");

        // Restore copies through verified nonoverwrite publication and keeps the checkpoint.
        string restored = Path.Combine(root, "restored.xlsx");
        var restore = Data(await tools.RestoreCheckpoint(checkpointA, restored, first));
        Check(Revision(restored) == first && Revision(checkpointA) == first && restore.GetProperty("restore").GetProperty("output").GetProperty("revision").GetString() == first, "restore publishes exact checkpoint bytes and retains the checkpoint");
        string existingRevision = Revision(working);
        Error(await tools.RestoreCheckpoint(checkpointA, working, first), "output_exists", "restore never replaces an existing file");
        Check(Revision(working) == existingRevision, "existing output unchanged after refused restore");
        Error(await tools.RestoreCheckpoint(checkpointA, Path.Combine(root, "stale.xlsx"), second), "stale_revision", "restore requires the checkpoint revision");
        Check(!File.Exists(Path.Combine(root, "stale.xlsx")), "stale restore publishes nothing");
        Error(await tools.RestoreCheckpoint(checkpointA, Path.Combine(root, "kind.docx"), first), "invalid_input", "restore keeps the document kind");
        Error(await tools.RestoreCheckpoint(working, Path.Combine(root, "plain.xlsx"), existingRevision), "not_checkpoint", "restore refuses a non-checkpoint name");
        Error(await tools.RestoreCheckpoint(checkpointA, checkpointA, first), "overwrite_required", "restore onto the checkpoint itself is refused");

        // Delete: stale revision, busy file, then exact revision through one handle.
        Error(tools.DeleteCheckpoint(checkpointA, second), "stale_revision", "delete with stale revision is refused");
        Check(File.Exists(checkpointA), "stale delete retains the checkpoint");
        Error(tools.DeleteCheckpoint(checkpointA, ""), "invalid_input", "delete requires an expectedRevision");
        using (var reader = new FileStream(checkpointA, FileMode.Open, FileAccess.Read, FileShare.Read))
            Error(tools.DeleteCheckpoint(checkpointA, first), "file_busy", "delete refuses a checkpoint open elsewhere");
        Check(File.Exists(checkpointA), "busy delete retains the checkpoint");
        var deleted = Data(tools.DeleteCheckpoint(checkpointA, first));
        Check(!File.Exists(checkpointA) && deleted.GetProperty("deleted").GetProperty("revision").GetString() == first, "delete with exact revision removes only that checkpoint");
        Check(File.Exists(checkpointB) && File.Exists(restored) && File.Exists(working), "other checkpoints and documents remain");
        Error(tools.DeleteCheckpoint(checkpointA, first), "file_not_found", "second delete reports a missing checkpoint");
        string readOnly = Path.Combine(root, Name(".xlsx"));
        File.Copy(working, readOnly);
        File.SetAttributes(readOnly, FileAttributes.ReadOnly);
        Error(tools.DeleteCheckpoint(readOnly, Revision(readOnly)), "delete_refused", "read-only checkpoint is not deleted");
        Check(File.Exists(readOnly), "read-only checkpoint retained");
        File.SetAttributes(readOnly, FileAttributes.Normal);
        Data(tools.DeleteCheckpoint(readOnly, Revision(readOnly)));
        Check(!File.Exists(readOnly), "checkpoint deleted after the user clears read-only");

        // Refusals: non-checkpoint names, outside the root, and internal Folira paths.
        foreach (string decoy in decoys.Append(working).Append(restored))
        {
            Error(tools.DeleteCheckpoint(decoy, Revision(decoy)), "not_checkpoint", "delete refuses " + Path.GetFileName(decoy));
            Check(File.Exists(decoy), "refused name retained: " + Path.GetFileName(decoy));
        }
        Error(tools.DeleteCheckpoint(Path.Combine(root, "*.xlsx"), first), "invalid_path", "wildcard delete is refused");
        Error(tools.DeleteCheckpoint(checkpointB + ":stream", second), "invalid_path", "alternate stream delete is refused");
        string external = Path.Combine(outside, Name(".xlsx"));
        File.Copy(working, external);
        Error(tools.DeleteCheckpoint(external, Revision(external)), "out_of_root", "delete outside the root is refused");
        Check(File.Exists(external), "outside checkpoint retained");
        string directoryNamed = Path.Combine(root, Name(".xlsx"));
        Directory.CreateDirectory(directoryNamed);
        Error(tools.DeleteCheckpoint(directoryNamed, first), "not_regular_file", "checkpoint-named directory is refused");
        Check(Directory.Exists(directoryNamed), "checkpoint-named directory retained");

        // Junctions are created without elevation, as in the foundation tests.
        string junctionTarget = Path.Combine(outside, "target");
        Directory.CreateDirectory(junctionTarget);
        string targetCheckpoint = Path.Combine(junctionTarget, Name(".xlsx"));
        File.Copy(working, targetCheckpoint);
        string linkedDirectory = Path.Combine(root, "linked");
        await Junction(linkedDirectory, junctionTarget);
        try
        {
            string throughLink = Path.Combine(linkedDirectory, Path.GetFileName(targetCheckpoint));
            Error(tools.DeleteCheckpoint(throughLink, Revision(targetCheckpoint)), "reparse_point", "delete through a junction ancestor is refused");
            Error(await tools.RestoreCheckpoint(throughLink, Path.Combine(root, "via-link.xlsx"), Revision(targetCheckpoint)), "reparse_point", "restore through a junction ancestor is refused");
            Error(tools.ListCheckpoints(linkedDirectory), "reparse_point", "listing a junction directory is refused");
            Check(File.Exists(targetCheckpoint), "junction target checkpoint retained");
        }
        finally { Directory.Delete(linkedDirectory); }
        string namedJunction = Path.Combine(root, Name(".xlsx"));
        await Junction(namedJunction, junctionTarget);
        try
        {
            Check(Data(tools.ListCheckpoints(root)).GetProperty("checkpoints").EnumerateArray().Any(e => e.GetProperty("path").GetString() == namedJunction && e.GetProperty("status").GetString() == "not_regular_file"), "checkpoint-named junction listed as not a regular file");
            Error(tools.DeleteCheckpoint(namedJunction, first), "reparse_point", "checkpoint-named junction is refused");
            Check(Directory.Exists(namedJunction) && File.Exists(targetCheckpoint), "junction and its target retained");
        }
        finally { Directory.Delete(namedJunction); }
        string fileLink = Path.Combine(root, Name(".xlsx"));
        try
        {
            File.CreateSymbolicLink(fileLink, targetCheckpoint);
            try
            {
                Error(tools.DeleteCheckpoint(fileLink, Revision(targetCheckpoint)), "reparse_point", "checkpoint-named file symlink is refused");
                Check(File.Exists(targetCheckpoint), "symlink target retained");
            }
            finally { File.Delete(fileLink); }
        }
        catch (IOException e) when ((e.HResult & 0xffff) == 1314)
        {
            Console.WriteLine("PENDING file symlink creation requires Windows privilege; junction checks above passed");
        }

        await Protocol(root, checkpointB, second);
        Check(Revision(checkpointB) == second, "remaining checkpoint unchanged by refused operations");
        Console.WriteLine("Checkpoint verification complete; synthetic fixtures only.");
    }

    static async Task Junction(string link, string target)
    {
        var info = new ProcessStartInfo("cmd.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        foreach (string argument in new[] { "/c", "mklink", "/J", link, target }) info.ArgumentList.Add(argument);
        using var process = Process.Start(info)!;
        await process.WaitForExitAsync();
        Check(process.ExitCode == 0, "create synthetic junction " + Path.GetFileName(link));
    }

    static async Task Protocol(string root, string checkpoint, string revision)
    {
        var start = Office.StartInfo("serve", "--root", root);
        var options = new StdioClientTransportOptions
        {
            Name = "Folira checkpoint test",
            Command = start.FileName,
            Arguments = start.ArgumentList.ToArray(),
            EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" },
            ShutdownTimeout = TimeSpan.FromSeconds(10),
        };
        await using var client = await McpClient.CreateAsync(new StdioClientTransport(options));
        var tools = await client.ListToolsAsync();
        Check(new[] { "list_checkpoints", "restore_checkpoint", "delete_checkpoint" }.All(n => tools.Any(t => t.Name == n)), "official SDK discovers checkpoint tools");
        Check(tools.Where(t => t.Name.EndsWith("_checkpoint") || t.Name == "list_checkpoints").All(t => t.Description!.Contains("proves only the name")), "tool descriptions state that the name does not prove origin");
        var listed = Data(await client.CallToolAsync("list_checkpoints", new Dictionary<string, object?> { ["path"] = root }));
        Check(Listed(listed).Contains(checkpoint), "official SDK lists checkpoints");
        string output = Path.Combine(root, "sdk-restored.xlsx");
        Data(await client.CallToolAsync("restore_checkpoint", new Dictionary<string, object?> { ["checkpointPath"] = checkpoint, ["outputPath"] = output, ["expectedRevision"] = revision }));
        Check(Revision(output) == revision, "official SDK restores a checkpoint");
        Error(await client.CallToolAsync("delete_checkpoint", new Dictionary<string, object?> { ["path"] = output, ["expectedRevision"] = revision }), "not_checkpoint", "official SDK delete refuses a restored document");
    }
}
