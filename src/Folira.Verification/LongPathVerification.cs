using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// Direct-only checks with real files on both sides of the former 240-character limit, around
// MAX_PATH and well beyond it. Office is never started: native routes are checked for what
// they would hand to Office, with FOLIRA_DISABLE_OFFICE=1 around the backend calls.
public static class LongPathVerification
{
    static readonly int[] Lengths = [239, 241, 259, 260, 261, 400, 1000];

    static void Check(bool value, string label)
    {
        if (!value) throw new InvalidOperationException("FAIL: long path " + label);
        Console.WriteLine("PASS: long path " + label);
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
        Check(actual == code, label + " (" + code + (actual == code ? "" : ", got " + actual) + ")");
    }

    static async Task Refused(Func<Task> operation, string code, string label)
    {
        try { await operation(); }
        catch (FoliraException e) when (e.Code == code) { Check(true, label + " (" + code + ")"); return; }
        Check(false, label + " (" + code + ")");
    }

    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    static WorkbookInput Book(string text) => new([new("Data", [new("A1", text: "Key"), new("A2", text: text)])]);

    // An absolute path of exactly `length` characters below `directory`: 60-character folder
    // names, then one file name padded to the remaining length.
    static string PathOfLength(string directory, int length, string prefix, string extension)
    {
        int segment = 0;
        while (length - directory.Length - 1 > 80)
            directory = Path.Combine(directory, $"segment-{segment++:D2}-" + new string('s', 49));
        int padding = length - directory.Length - 1 - prefix.Length - extension.Length;
        return Path.Combine(directory, prefix + new string('n', padding) + extension);
    }

    static string Sibling(string path, string prefix) => Path.Combine(Path.GetDirectoryName(path)!, prefix + Path.GetFileName(path)[prefix.Length..]);

    static CallToolResult Read(Tools tools, string path) => tools.ReadRanges(path, [new RangeSelection("Data", "A1:B2")]);

    static int FoliraDirectories(string directory) => Directory.GetDirectories(directory, ".folira-*").Length;

    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh long-path test directory");
        string root = Path.Combine(directory, "root");
        Directory.CreateDirectory(root);
        string fixtures = Path.Combine(directory, "fixtures");
        Fixture.Create(fixtures, 10);
        var policy = new FilePolicy([root]);
        using var tools = new Tools(policy);

        foreach (int length in Lengths)
        {
            string baseDirectory = Path.Combine(root, "L" + length);
            if (baseDirectory.Length + 20 > length)
            {
                Console.WriteLine($"SKIP: long path {length}: the test directory is already {baseDirectory.Length} characters deep");
                continue;
            }
            await DocumentRoutes(tools, PathOfLength(baseDirectory, length, "doc-", ".xlsx"), length);
            await PdfRoute(tools, PathOfLength(baseDirectory, length, "pdf-", ".pdf"), length);
        }

        await Refusals(tools, policy, directory, root, fixtures);
        await OfficeBoundaries(tools, root, fixtures);
        await StdioRead(root);
        Console.WriteLine("Long-path regression complete; synthetic fixtures only.");
    }

    static async Task DocumentRoutes(Tools tools, string workbook, int length)
    {
        string folder = Path.GetDirectoryName(workbook)!;
        Directory.CreateDirectory(folder);
        Check(workbook.Length == length, $"{length}: fixture path has the intended length");

        var created = Data(await tools.CreateWorkbook(workbook, Book("ITEM-001")));
        string revision = created.GetProperty("output").GetProperty("revision").GetString()!;
        Check(Revision(workbook) == revision, $"{length}: create publishes through a staged long directory");

        var read = Data(Read(tools, workbook));
        Check(read.GetProperty("source").GetProperty("revision").GetString() == revision && read.GetProperty("result").GetProperty("items").GetArrayLength() > 0, $"{length}: read");
        Check(Data(tools.SearchValues(workbook, "ITEM-001")).ToString().Contains("ITEM-001", StringComparison.Ordinal), $"{length}: search");

        string copy = Sibling(workbook, "cpy-");
        Data(await tools.CreateWorkingCopy(workbook, copy, revision));
        Check(copy.Length == length && File.ReadAllBytes(copy).SequenceEqual(File.ReadAllBytes(workbook)), $"{length}: working copy");

        var edit = Data(await tools.EditWorkbook(copy, copy, revision, Book("ITEM-002"), true));
        string checkpoint = edit.GetProperty("checkpoint").GetProperty("path").GetString()!;
        Check(Path.GetDirectoryName(checkpoint) == folder && Revision(checkpoint) == revision && Revision(copy) != revision, $"{length}: same-copy edit retains a checkpoint next to the document");

        var listed = Data(tools.ListCheckpoints(copy)).GetProperty("checkpoints").EnumerateArray().Select(e => e.GetProperty("path").GetString()).ToArray();
        Check(listed.SequenceEqual([checkpoint]), $"{length}: checkpoint list");

        string restored = Sibling(workbook, "rst-");
        Data(await tools.RestoreCheckpoint(checkpoint, restored, revision));
        Check(Revision(restored) == revision && File.Exists(checkpoint), $"{length}: checkpoint restore");

        var deleted = Data(tools.DeleteCheckpoint(checkpoint, revision));
        Check(!File.Exists(checkpoint) && deleted.GetProperty("deleted").GetProperty("revision").GetString() == revision, $"{length}: checkpoint delete");
        Check(FoliraDirectories(folder) == 0, $"{length}: no staging directory left next to the document");
    }

    static async Task PdfRoute(Tools tools, string pdf, int length)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(pdf)!);
        RenderVerification.PdfFixture(pdf);
        var rendered = Data(await tools.RenderPages(pdf, [2], 128, 128));
        string id = rendered.GetProperty("artifacts")[0].GetProperty("id").GetString()!;
        var artifact = await tools.GetRenderArtifact(id);
        Data(artifact);
        Check(pdf.Length == length && artifact.Content.OfType<ImageContentBlock>().Single().DecodedData.Length > 8, $"{length}: PDF page render and artifact retrieval");
        Data(await tools.ClearRenderCache());
    }

    static async Task Refusals(Tools tools, FilePolicy policy, string directory, string root, string fixtures)
    {
        string outside = PathOfLength(Path.Combine(directory, "root-other"), 400, "out-", ".xlsx");
        Directory.CreateDirectory(Path.GetDirectoryName(outside)!);
        File.Copy(Path.Combine(fixtures, "synthetic.xlsx"), outside);
        Error(Read(tools, outside), "out_of_root", "400: sibling outside the allow root is refused");

        // A junction placed beyond MAX_PATH: the ancestor guard must still open and inspect it.
        string target = Path.Combine(root, "junction-target");
        Directory.CreateDirectory(target);
        File.Copy(Path.Combine(fixtures, "synthetic.xlsx"), Path.Combine(target, "synthetic.xlsx"));
        // mklink cannot reach a path beyond MAX_PATH when the host has long paths disabled, so the
        // junction is created below short folder names, which .NET then renames (deepest
        // first) to 60-character names until the junction lies beyond MAX_PATH.
        string deep = Path.Combine(root, "junction");
        var shortNames = new List<string>();
        for (int length = deep.Length; length < 270; length += 61) shortNames.Add(shortNames.Count.ToString(System.Globalization.CultureInfo.InvariantCulture));
        string shallow = Path.Combine([deep, .. shortNames]);
        Directory.CreateDirectory(shallow);
        var info = new ProcessStartInfo("cmd.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        foreach (string argument in new[] { "/c", "mklink", "/J", Path.Combine(shallow, "link"), target }) info.ArgumentList.Add(argument);
        int created;
        using (var mklink = Process.Start(info)!) { await mklink.WaitForExitAsync(); created = mklink.ExitCode; }
        for (int level = shortNames.Count; level > 0; level--)
        {
            string current = Path.Combine([deep, .. shortNames.Take(level)]);
            // A file-system filter can briefly hold a directory that just received a junction or
            // a renamed child (seen on some D: volumes); retry the rename instead of failing setup.
            for (var started = Stopwatch.StartNew(); ; await Task.Delay(100))
            {
                try { Directory.Move(current, Path.Combine(Path.GetDirectoryName(current)!, new string('j', 60))); break; }
                catch (IOException) when (started.ElapsedMilliseconds < 10000) { }
            }
        }
        deep = Path.Combine([deep, .. shortNames.Select(_ => new string('j', 60))]);
        string link = Path.Combine(deep, "link");
        Check(created == 0 && link.Length > 260 && new DirectoryInfo(link).LinkTarget is not null, "create synthetic junction beyond MAX_PATH");
        try
        {
            string through = Path.Combine(link, "synthetic.xlsx");
            Error(Read(tools, through), "reparse_point", $"{through.Length}: junction ancestor refused for reads");
            string revision = Revision(Path.Combine(target, "synthetic.xlsx"));
            Error(await tools.CreateWorkingCopy(Path.Combine(target, "synthetic.xlsx"), Path.Combine(link, "copy.xlsx"), revision), "reparse_point", "junction ancestor refused for outputs");
            Check(!File.Exists(Path.Combine(target, "copy.xlsx")), "nothing published through the junction");
        }
        finally { Directory.Delete(link); }

        // The supported bound is exact; derived and component limits are refused by name.
        var builder = new System.Text.StringBuilder(Path.GetPathRoot(root));
        while (LongPath.MaxLength - builder.Length > 201) builder.Append('a', 200).Append('\\');
        string atLimit = builder.Append('b', LongPath.MaxLength - builder.Length).ToString();
        Check(atLimit.Length == LongPath.MaxLength && new FilePolicy(true, [], []).Authorize(atLimit) == atLimit, $"{LongPath.MaxLength}: maximum supported length is accepted by policy");
        Error(Read(tools, atLimit + "c"), "path_too_long", $"{LongPath.MaxLength + 1}: longer path refused");
        Error(Read(tools, Path.Combine(root, new string('c', 256) + ".xlsx")), "path_too_long", "name above 255 characters refused");
        Error(Read(tools, @"\\?\" + PathOfLength(Path.Combine(root, "L400"), 400, "doc-", ".xlsx")), "invalid_path", "extended-length input form stays refused");
        Error(Read(tools, PathOfLength(Path.Combine(root, "L400"), 400, "doc-", ".xlsx") + ":stream"), "invalid_path", "alternate stream on a long path stays refused");
        Error(Read(tools, Path.Combine(PathOfLength(Path.Combine(root, "L400"), 400, "doc-", ".xlsx"), "..", "..", "x.xlsx")), "invalid_path", "traversal in a long path stays refused");
        Check(policy.InternalDirectories.Length == 0, "internal cache registry is empty after long-path routes");
    }

    static async Task OfficeBoundaries(Tools tools, string root, string fixtures)
    {
        string folder = Path.Combine(root, "office");
        string workbook = PathOfLength(folder, 400, "doc-", ".xlsx"), document = PathOfLength(folder, 400, "doc-", ".docx");
        Directory.CreateDirectory(Path.GetDirectoryName(workbook)!);
        File.Copy(Path.Combine(fixtures, "synthetic.xlsx"), workbook);
        File.Copy(Path.Combine(fixtures, "synthetic.docx"), document);
        string? previous = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
        try
        {
            // backend_unavailable (rather than office_path_too_long) shows that Office would
            // receive the short snapshot and temporary PDF paths, never the long document paths.
            Error(await tools.RenderRange(workbook, "Data", "A1:D10"), "backend_unavailable", "400: render_range hands Office a snapshot, not the source path");
            string exported = Sibling(document, "pdf-")[..^5] + ".pdf";
            Error(await tools.ExportPdf(document, exported), "backend_unavailable", "400: export_pdf stages under TEMP and publishes the long output itself");
            Check(!File.Exists(exported) && FoliraDirectories(Path.GetDirectoryName(document)!) == 0, "refused export leaves nothing next to the output");

            // Recalculation saves its staged copy next to the output, so Excel would see that path.
            string recalculated = Sibling(workbook, "cal-");
            Error(await tools.RecalculateWorkbook(workbook, recalculated, "Data", "A1:D3"), "office_path_too_long", "400: recalculation next to a long output is refused before Excel starts");
            Check(!File.Exists(recalculated) && FoliraDirectories(Path.GetDirectoryName(workbook)!) == 0, "refused recalculation creates no staging directory");
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previous); }

        await Refused(() => Office.RunAsync("word", document, Path.Combine(root, "unused.pdf"), ""), "office_path_too_long", $"Office worker never receives a path above {LongPath.MaxOfficeLength} characters");
        await Refused(() => Pdf.PageCountAsync(PathOfLength(folder, 260, "pdf-", ".pdf")), "pdf_path_too_long", "Windows.Data.Pdf never receives a path of MAX_PATH or more");
    }

    static async Task StdioRead(string root)
    {
        string workbook = PathOfLength(Path.Combine(root, "L400"), 400, "doc-", ".xlsx");
        var start = Office.StartInfo("serve", "--root", root);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira long paths", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        var read = Data(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = workbook, ["ranges"] = new[] { new RangeSelection("Data", "A1:B2") } }));
        Check(read.GetProperty("source").GetProperty("revision").GetString() == "sha256:" + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(LongPath.Win32(workbook)))).ToLowerInvariant() && read.GetProperty("result").GetProperty("items").GetArrayLength() == 2, "400: stdio read through the server");
    }
}
