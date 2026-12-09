using System.Diagnostics;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Client;

namespace Folira;

public static class FoundationVerification
{
    static void Check(bool condition, string name) { if (!condition) throw new Exception("FAIL " + name); Console.WriteLine("PASS " + name); }
    static JsonElement Json(CallToolResult r) => JsonDocument.Parse(r.Content.OfType<TextContentBlock>().First().Text).RootElement.Clone();
    static async Task WaitForIdleAsync()
    {
        var clock = Stopwatch.StartNew();
        while (Office.Busy && clock.Elapsed < TimeSpan.FromSeconds(10)) await Task.Delay(25);
        // Late-completion continuations release leases immediately after the lane itself.
        await Task.Delay(50);
    }
    static string Code(CallToolResult r) => Json(r).GetProperty("error").GetProperty("code").GetString()!;
    // Policy and revision checks use the supported range reader; the M0 read_document prototype is gone.
    static CallToolResult Read(Tools tools, string path, string? expectedRevision = null) => tools.ReadRanges(path, [new RangeSelection("Data", "A1:L20")], expectedRevision: expectedRevision);
    public static async Task RunAsync(string directory)
    {
        Directory.CreateDirectory(directory);
        await LongPathVerification.RunAsync(Path.Combine(directory, "long-paths"));
        string root = Path.Combine(directory, "root"), sibling = Path.Combine(directory, "root-other");
        Fixture.Create(root, 100); Fixture.Create(sibling, 10);
        Check(new FilePolicy([Path.GetPathRoot(root)!]).Authorize(Path.Combine(root, "synthetic.xlsx")) == Path.Combine(root, "synthetic.xlsx"), "drive root separator boundary");
        bool noRoots = false, invalidRoot = false;
        try { _ = new FilePolicy([]); } catch (FoliraException e) { noRoots = e.Code == "roots_required"; }
        try { _ = new FilePolicy([Path.Combine(directory, "missing-root")]); } catch (FoliraException e) { invalidRoot = e.Code == "invalid_root"; }
        Check(noRoots && invalidRoot, "missing/invalid configured roots rejected");
        var noRootInfo = Office.StartInfo("serve", "--access", "restricted"); noRootInfo.Environment.Remove("FOLIRA_ROOTS");
        using (var noRoot = Process.Start(noRootInfo)!)
        {
            string noRootOut = await noRoot.StandardOutput.ReadToEndAsync(), noRootErr = await noRoot.StandardError.ReadToEndAsync();
            await noRoot.WaitForExitAsync();
            Check(noRoot.ExitCode != 0 && noRootOut.Length == 0 && noRootErr.Contains("roots_required"), "restricted serve without allows fails closed on stderr");
        }
        var policy = new FilePolicy([root]); var tools = new Tools(policy);
        string path = Path.Combine(root, "synthetic.xlsx");
        var good = Read(tools, path);
        Check(good.IsError != true, "configured root read");
        string revision = Json(good).GetProperty("data").GetProperty("source").GetProperty("revision").GetString()!;
        Check(revision.StartsWith("sha256:") && Read(tools, path, revision).IsError != true, "SHA256 revision precondition");
        Check(Code(Read(tools, path, "sha256:stale")) == "stale_revision", "stale revision rejected");
        foreach (string invalid in new[] { "relative.xlsx", @"\\server\share\a.xlsx", @"\\?\C:\a.xlsx", path + ":hidden", Path.Combine(root, "..", "root-other", "synthetic.xlsx") })
            Check(Code(Read(tools, invalid)) == "invalid_path", "invalid path rejected");
        Check(Code(Read(tools, Path.Combine(sibling, "synthetic.xlsx"))) == "out_of_root", "sibling prefix rejected");
        Check(Code(Read(tools, Path.Combine(root, "missing.xlsx"))) == "file_not_found", "missing file actionable");
        Check(Code(tools.ReadRanges(path, [new RangeSelection("Data", "A1:L1667")])) == "invalid_input", "input bounds");
        Check(Contract.Result("bound", new { text = new string('x', Contract.MaxJsonBytes + 1) }).IsError == true, "serialized output bounds");
        using (var held = policy.OpenSource(path))
        {
            bool blocked = false; try { using var writer = File.Open(path, FileMode.Open, FileAccess.Write, FileShare.ReadWrite); } catch (IOException) { blocked = true; }
            Check(blocked, "source lease refuses concurrent writers");
        }
        // Excel and Word hold an open document for reading and writing and share only reads.
        using (var office = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
        {
            var open = Read(tools, path);
            var source = Json(open).GetProperty("data").GetProperty("source");
            Check(open.IsError != true && source.GetProperty("revision").GetString() == revision && source.GetProperty("openElsewhere").GetString() == SourceLease.OpenElsewhereNote,
                "a file open in another program is read from a private copy of its saved version and says so");
            Check(!policy.InternalDirectories.Any(), "the private copy of an open file is removed after the read");
            var session = Json(tools.OpenReadSession(path)).GetProperty("data");
            string sessionId = session.GetProperty("sessionId").GetString()!;
            Check(session.GetProperty("source").TryGetProperty("openElsewhere", out _) && tools.ReadRanges(path, [new RangeSelection("Data", "A1:B2")], sessionId: sessionId).IsError != true,
                "a read session on a file open elsewhere reads its private copy");
            tools.CloseReadSession(sessionId);
            Check(Code(await tools.EditWorkbook(path, path, revision, new WorkbookInput([new SheetInput("Data", [new CellInput("A1", text: "changed")])]), overwrite: true)) == "file_busy",
                "a file open in another program is never replaced in place");
        }
        Check(Json(Read(tools, path)).GetProperty("data").GetProperty("source").GetProperty("revision").GetString() == revision && !Json(Read(tools, path)).GetProperty("data").GetProperty("source").TryGetProperty("openElsewhere", out _),
            "a closed file is read directly again");
        using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Check(Code(Read(tools, path)) == "file_busy", "a file locked against all readers is refused as file_busy");
        string link = Path.Combine(root, "junction");
        try
        {
            Directory.CreateSymbolicLink(link, sibling);
            try { Check(Code(Read(tools, Path.Combine(link, "synthetic.xlsx"))) == "reparse_point", "directory symlink bypass rejected"); }
            finally { Directory.Delete(link); }
        }
        catch (IOException e) when ((e.HResult & 0xffff) == 1314) { Console.WriteLine("PENDING directory symlink creation requires Windows privilege; junction test follows"); }
        string junction = Path.Combine(root, "junction2");
        var junctionInfo = new ProcessStartInfo("cmd.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        junctionInfo.ArgumentList.Add("/c"); junctionInfo.ArgumentList.Add("mklink"); junctionInfo.ArgumentList.Add("/J"); junctionInfo.ArgumentList.Add(junction); junctionInfo.ArgumentList.Add(sibling);
        using (var mk = Process.Start(junctionInfo)!) { await mk.WaitForExitAsync(); Check(mk.ExitCode == 0, "create synthetic junction"); }
        try { Check(Code(Read(tools, Path.Combine(junction, "synthetic.xlsx"))) == "reparse_point", "junction bypass rejected"); }
        finally { Directory.Delete(junction); }
        string fileLink = Path.Combine(root, "linked.xlsx");
        try
        {
            File.CreateSymbolicLink(fileLink, Path.Combine(sibling, "synthetic.xlsx"));
            try { Check(Code(Read(tools, fileLink)) == "reparse_point", "file symlink bypass rejected"); }
            finally { File.Delete(fileLink); }
        }
        catch (IOException e) when ((e.HResult & 0xffff) == 1314) { Console.WriteLine("PENDING file symlink creation requires Windows privilege"); }
        string leaseDir;
        using (var lease = new ArtifactLease(policy)) { leaseDir = lease.DirectoryPath; File.WriteAllText(Path.Combine(leaseDir, "preview.pdf"), "synthetic"); }
        Check(!Directory.Exists(leaseDir), "temporary artifact lease cleaned");
        Check(Code(await tools.RenderRange(path, "Data", "A99990:K100999")) == "selection_limit", "oversized deep render selection refused before native activation");
        string? oldDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
        try
        {
            Check(Code(await tools.RenderRange(path, "Data", "A1:D10")) == "backend_unavailable", "missing backend actionable");
            var start = Office.StartInfo("serve", "--root", root);
            await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" } }));
            var read = await client.CallToolAsync("read_ranges", new Dictionary<string, object?> { ["path"] = path, ["ranges"] = new[] { new RangeSelection("Data", "A1:D3") } });
            Check(read.IsError != true, "Office-disabled MCP startup/direct read");
            var denied = await client.CallToolAsync("read_ranges", new Dictionary<string, object?> { ["path"] = Path.Combine(sibling, "synthetic.xlsx"), ["ranges"] = new[] { new RangeSelection("Data", "A1:D3") } });
            Check(Code(denied) == "out_of_root", "MCP policy error envelope");
            var doctor = Office.StartInfo("doctor", "--test-office");
            using var dp = Process.Start(doctor)!; string output = await dp.StandardOutput.ReadToEndAsync(); await dp.WaitForExitAsync();
            Check(dp.ExitCode != 0 && output.Contains("unavailable"), "doctor live failure exits nonzero");
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", oldDisabled); }
        string latePdf = Path.Combine(root, "unused.pdf"); bool released = false;
        string timeout = await Office.RunAsync("excel", "900", latePdf, "", testWorker: true, timeoutOverride: TimeSpan.FromMilliseconds(80), onLateCompletion: () => released = true);
        using (var r = JsonDocument.Parse(timeout)) Check(r.RootElement.GetProperty("workMayStillBeRunning").GetBoolean(), "timeout explicitly reports running work");
        Check(Office.Busy && Read(tools, path).IsError != true, "native quarantine leaves direct reads usable");
        using (var r = JsonDocument.Parse(await Office.RunAsync("excel", "10", latePdf, "", testWorker: true))) Check(r.RootElement.GetProperty("code").GetString() == "native_busy", "no overlapping replacement worker");
        await WaitForIdleAsync();
        Check(!Office.Busy && released, "native lane/leases released only after worker exit/drain");
        using (var cancel = new CancellationTokenSource(80))
        using (var r = JsonDocument.Parse(await Office.RunAsync("excel", "900", latePdf, "", testWorker: true, cancellationToken: cancel.Token)))
            Check(r.RootElement.GetProperty("code").GetString() == "native_cancelled" && Office.Busy, "cancellation quarantines running work");
        await WaitForIdleAsync();
        Check(!Office.Busy, "cancelled worker eventually exits");
        // The product waits for a busy lane (the host sets the wait to zero to observe the
        // refusals above): a second request runs after the first instead of failing at once.
        Office.LaneWait = TimeSpan.FromSeconds(10);
        try
        {
            Task<string> first = Office.RunAsync("excel", "400", latePdf, "", testWorker: true);
            var held = Stopwatch.StartNew();
            while (!Office.Busy && held.Elapsed < TimeSpan.FromSeconds(5)) await Task.Delay(10);
            Check(Office.Busy, "first native request holds the lane");
            using (var r = JsonDocument.Parse(await Office.RunAsync("excel", "10", latePdf, "", testWorker: true)))
                Check(r.RootElement.GetProperty("success").GetBoolean() && first.IsCompleted, "a busy native lane delays the next request until the earlier one ends instead of refusing it");
            using (var r = JsonDocument.Parse(await first)) Check(r.RootElement.GetProperty("success").GetBoolean(), "the earlier native request completes normally");
        }
        finally { Office.LaneWait = TimeSpan.Zero; }
        await WaitForIdleAsync();
        var protocol = Office.StartInfo("serve", "--root", root); protocol.RedirectStandardInput = true;
        protocol.Environment["FOLIRA_DISABLE_OFFICE"] = "1";
        using (var server = Process.Start(protocol)!)
        {
            var stderr = server.StandardError.ReadToEndAsync();
            await server.StandardInput.WriteLineAsync("{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"initialize\",\"params\":{\"protocolVersion\":\"2025-11-25\",\"capabilities\":{},\"clientInfo\":{\"name\":\"synthetic\",\"version\":\"1\"}}}");
            await server.StandardInput.FlushAsync();
            string firstLine = await server.StandardOutput.ReadLineAsync().WaitAsync(TimeSpan.FromSeconds(10)) ?? "";
            server.StandardInput.Close();
            string remainder = await server.StandardOutput.ReadToEndAsync();
            await server.WaitForExitAsync();
            string lines = firstLine + "\n" + remainder; await stderr;
            Check(lines.Split('\n', StringSplitOptions.RemoveEmptyEntries).All(line => JsonDocument.Parse(line).RootElement.TryGetProperty("jsonrpc", out _)) && lines.Contains("jsonrpc"), "stdio stdout contains protocol only");
        }
        bool unknownLeaseReleased = false;
        using (var unknown = JsonDocument.Parse(await Office.RunAsync("excel", "malformed", latePdf, "", testWorker: true, testUnknown: true, onLateCompletion: () => unknownLeaseReleased = true)))
            Check(unknown.RootElement.GetProperty("code").GetString() == "cleanup_unknown" && unknown.RootElement.GetProperty("workMayStillBeRunning").GetBoolean(), "malformed native protocol never claims stopped work");
        Check(Office.Busy && !unknownLeaseReleased && Read(tools, path).IsError != true, "unknown cleanup latches native lane and retains leases; direct reads usable");
        Console.WriteLine("Foundation regression complete; synthetic fixtures only.");
    }
}
