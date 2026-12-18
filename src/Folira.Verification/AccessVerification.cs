using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Globalization;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Client;
using ModelContextProtocol.Server;

namespace Folira;

public static class AccessVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static void Refused(Action operation, string code) { try { operation(); } catch (FoliraException e) when (e.Code == code) { Check(true, "access refusal " + code); return; } throw new InvalidOperationException("Expected " + code); }
    static JsonElement Data(CallToolResult r) { using var j = JsonDocument.Parse(r.Content.OfType<TextContentBlock>().First().Text); if (r.IsError == true) throw new InvalidOperationException(j.RootElement.ToString()); return j.RootElement.GetProperty("data").Clone(); }
    static void Error(CallToolResult r, string code) { using var j = JsonDocument.Parse(r.Content.OfType<TextContentBlock>().First().Text); Check(r.IsError == true && j.RootElement.GetProperty("error").GetProperty("code").GetString() == code, "tool policy refusal " + code); }
    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use fresh access-test directory");
        Directory.CreateDirectory(directory);
        string a = Path.Combine(directory, "downloads"), b = Path.Combine(directory, "documents"), denied = Path.Combine(a, "private"), sibling = a + "-other";
        Fixture.Create(a, 10); Directory.CreateDirectory(b); Directory.CreateDirectory(denied); Directory.CreateDirectory(sibling);
        string source = Path.Combine(a, "synthetic.xlsx"), copy = Path.Combine(b, "copy.xlsx"), revision = "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source))).ToLowerInvariant();
        var broad = new FilePolicy(true, [], [denied]);
        Check(broad.Authorize(source) == source && broad.Authorize(copy) == copy, "local access spans different folders");
        Refused(() => broad.Authorize(Path.Combine(denied, "secret.xlsx")), "access_denied");
        var restricted = new FilePolicy(false, [a, b], [denied]);
        Check(restricted.Authorize(copy) == copy, "restricted output in second explicit allow folder");
        Refused(() => restricted.Authorize(Path.Combine(denied, "secret.xlsx")), "access_denied");
        Refused(() => restricted.Authorize(Path.Combine(sibling, "x.xlsx")), "out_of_root");
        Refused(() => new FilePolicy(false, [], []), "roots_required");
        Refused(() => broad.Authorize(@"\\server\share\file.xlsx"), "invalid_path");
        Refused(() => broad.Authorize(source + ":stream"), "invalid_path");
        Refused(() => broad.Authorize(a + @"\..\documents\x.xlsx"), "invalid_path");
        using (var artifacts = new ArtifactLease(restricted))
        {
            Check(!artifacts.DirectoryPath.StartsWith(a + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) && !artifacts.DirectoryPath.StartsWith(b + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) && Path.GetDirectoryName(artifacts.DirectoryPath) != Path.GetPathRoot(artifacts.DirectoryPath), "implicit internal cache separate from allowed document folders and drive root");
            Refused(() => restricted.Authorize(Path.Combine(artifacts.DirectoryPath, "source.xlsx")), "internal_path");
        }
        Check(restricted.InternalDirectories.Length == 0, "internal cache registry clears after known cleanup");
        using (var broadTools = new Tools(broad))
        {
            Data(await broadTools.CreateWorkingCopy(source, Path.Combine(b, "broad-copy.xlsx"), revision));
            Error(broadTools.CompareRanges(source, new("Data", "A1"), Path.Combine(denied, "blocked.xlsx"), new("Data", "A1")), "access_denied");
        }
        using (var tools = new Tools(restricted))
        {
            Data(await tools.CreateWorkingCopy(source, copy, revision));
            Check(File.ReadAllBytes(source).SequenceEqual(File.ReadAllBytes(copy)), "cross-folder working copy source unchanged");
            Data(tools.CompareRanges(source, new("Data", "A1:B2"), copy, new("Data", "A1:B2")));
            Error(await tools.CreateWorkingCopy(source, Path.Combine(denied, "refused.xlsx"), revision), "access_denied");
            var deniedSource = new Tools(new FilePolicy(true, [], [source]));
            using (deniedSource) Error(deniedSource.ReadRanges(source, [new("Data", "A1")]), "access_denied");
            string pdf = Path.Combine(a, "pages.pdf"); RenderVerification.PdfFixture(pdf);
            var rendered = Data(await tools.RenderPages(pdf, [1], 128, 128)); string id = rendered.GetProperty("artifacts")[0].GetProperty("id").GetString()!;
            Data(await tools.GetRenderArtifact(id));
            // Test-only in-process rule replacement proves retrieval reauthorizes source.
            restricted.Denied[0] = pdf;
            Error(await tools.GetRenderArtifact(id), "access_denied");
            restricted.Denied[0] = denied;
            Data(await tools.ClearRenderCache());
            Check(restricted.InternalDirectories.Length == 0, "render/retrieve/clear use separate cache and release owned artifacts");
        }
        var old = AccessOptions.Parse(["--root", a]).CreatePolicy(); Check(!old.LocalAccess && old.Roots.SequenceEqual([a]), "root alias selects restricted access");
        var opts = AccessOptions.Parse(["--access", "restricted", "--allow", a, "--deny", denied]); Check(!opts.LocalAccess && opts.Deny.SequenceEqual([denied]), "explicit mode/parser round-trip");
        Check(AccessOptions.Parse(opts.Arguments).Arguments.SequenceEqual(opts.Arguments), "normalized access CLI is stable");
        var previous = Environment.GetEnvironmentVariable("FOLIRA_ROOTS");
        try { Environment.SetEnvironmentVariable("FOLIRA_ROOTS", null); Check(AccessOptions.Parse([]).CreatePolicy().LocalAccess, "serve no access args defaults local"); Environment.SetEnvironmentVariable("FOLIRA_ROOTS", a); Check(!AccessOptions.Parse([]).CreatePolicy().LocalAccess, "legacy environment roots remain restricted"); Check(AccessOptions.Parse(["--access", "local"]).CreatePolicy().LocalAccess, "explicit local overrides environment roots"); }
        finally { Environment.SetEnvironmentVariable("FOLIRA_ROOTS", previous); }
        var start = Office.StartInfo("serve");
        await using (var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira broad-default access", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_ROOTS"] = "", ["FOLIRA_DISABLE_OFFICE"] = "1" } })))
        {
            var caps = Data(await client.CallToolAsync("capabilities", new Dictionary<string, object?>()));
            Check(caps.GetProperty("fileAccess").GetProperty("mode").GetString() == "local", "actual stdio no-root defaults local");
            Check(caps.GetProperty("limits").GetProperty("sourceBytes").GetInt64() == Contract.DefaultMaxSourceBytes, "actual stdio advertises default source limit");
            Data(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = source, ["ranges"] = new[] { new RangeSelection("Data", "A1:B2") } }));
            Data(await client.CallToolAsync("create_working_copy", new Dictionary<string, object?> { ["path"] = source, ["outputPath"] = Path.Combine(b, "sdk-default-copy.xlsx"), ["expectedRevision"] = revision }));
            Check(File.ReadAllBytes(source).SequenceEqual(File.ReadAllBytes(Path.Combine(b, "sdk-default-copy.xlsx"))), "actual broad stdio cross-folder copy preserves bytes");
        }
        long limit = new FileInfo(source).Length;
        string limitArgument = limit.ToString(CultureInfo.InvariantCulture);
        var sizedOptions = AccessOptions.Parse(["--root", a, "--max-source-bytes", limitArgument]);
        Check(AccessOptions.Parse(sizedOptions.Arguments).CreatePolicy().MaxSourceBytes == limit, "configured source limit survives descriptor round-trip");
        Refused(() => AccessOptions.Parse(["--max-source-bytes"]), "invalid_source_limit");
        foreach (string invalid in new[] { "0", "-1", "1.5", "9223372036854775808" })
            Refused(() => AccessOptions.Parse(["--max-source-bytes", invalid]), "invalid_source_limit");
        Refused(() => AccessOptions.Parse(["--max-source-bytes", "1", "--max-source-bytes", "2"]), "invalid_source_limit");

        string oversized = Path.Combine(a, "oversized.xlsx");
        File.Copy(source, oversized);
        using (var file = File.OpenWrite(oversized)) file.SetLength(limit + 1);
        Refused(() => { using var target = new RevisionTarget(oversized, revision, limit); }, "source_limit");
        var sizedStart = Office.StartInfo("serve", "--root", a, "--max-source-bytes", limitArgument);
        await using (var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira configured source limit", Command = sizedStart.FileName, Arguments = sizedStart.ArgumentList.ToArray() })))
        {
            var caps = Data(await client.CallToolAsync("capabilities", new Dictionary<string, object?>()));
            Check(caps.GetProperty("limits").GetProperty("sourceBytes").GetInt64() == limit, "actual stdio advertises configured source limit");
            Data(await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = source }));
            var refused = await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = oversized });
            Error(refused, "source_limit");
            using var problem = JsonDocument.Parse(refused.Content.OfType<TextContentBlock>().First().Text);
            Check(problem.RootElement.GetProperty("error").GetProperty("message").GetString()!.Contains(limitArgument + " bytes", StringComparison.Ordinal), "oversized source error reports configured limit");
        }
        await LargeFileConfirmationAsync(Path.Combine(directory, "large"));
        await File.WriteAllTextAsync(Path.Combine(directory, "access.json"), JsonSerializer.Serialize(new { status = "pass", localDefault = true, denyPrecedence = true, emptyRestrictedRefused = true, crossFolderCopyCompare = true, renderRetrieveSeparateCache = true, legacyRoot = true, uncAndReparse = "UNC rejected; existing reparse guards unchanged; no OneDrive hydration" }, Program.Json));
    }

    static (string Code, string Message, string Action) Problem(CallToolResult r)
    {
        using var j = JsonDocument.Parse(r.Content.OfType<TextContentBlock>().First().Text);
        if (r.IsError != true) return ("", "", "");
        var e = j.RootElement.GetProperty("error");
        return (e.GetProperty("code").GetString()!, e.GetProperty("message").GetString()!, e.GetProperty("action").GetString()!);
    }

    // Files above --max-source-bytes: the user is asked through MCP elicitation, only the user can
    // approve, an approval is remembered per file identity, and the hard ceilings are never asked about.
    static async Task LargeFileConfirmationAsync(string root)
    {
        Directory.CreateDirectory(root);
        const long limit = 1000;
        string Csv(string name, int records) { string path = Path.Combine(root, name); File.WriteAllText(path, "Key,Value\n" + string.Concat(Enumerable.Range(1, records).Select(i => $"k{i},v{i}\n")), new UTF8Encoding(false)); return path; }
        string big = Csv("big.csv", 400), other = Csv("other.csv", 300), huge = Csv("huge.csv", 6000), small = Csv("small.csv", 5);
        Fixture.Create(Path.Combine(root, "fixture"), 10);
        string book = Path.Combine(root, "book.xlsx");
        File.Move(Path.Combine(root, "fixture", "synthetic.xlsx"), book);
        long readCeiling = new FileInfo(huge).Length - 1, processCeiling = new FileInfo(book).Length + 10_000;
        string junk = Path.Combine(root, "junk.xlsx");
        File.WriteAllBytes(junk, new byte[processCeiling + 1]);
        Check(new FileInfo(big).Length > limit && new FileInfo(other).Length > limit && new FileInfo(book).Length > limit && new FileInfo(small).Length <= limit && new FileInfo(big).Length < readCeiling, "large-file fixtures sit between the limit and the ceilings");
        string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

        // Every tool argument that names a source file is known to the confirmation step.
        foreach (var method in typeof(Tools).GetMethods())
        {
            if (method.GetCustomAttribute<McpServerToolAttribute>() is not { } tool || tool.Name is "list_checkpoints" or "report_issue") continue; // a directory to list; a path only named in a report
            foreach (var parameter in method.GetParameters().Where(p => p.ParameterType == typeof(string) && (p.Name == "path" || p.Name!.EndsWith("Path", StringComparison.Ordinal)) && p.Name != "outputPath"))
                Check(LargeFiles.SourceArgumentNames(tool.Name!).Contains(parameter.Name!), $"{tool.Name} {parameter.Name} is asked about when large");
        }

        // In process there is no client to ask: every route refuses an unconfirmed large file, text (a).
        var policy = new FilePolicy(false, [root], [], limit);
        using (var tools = new Tools(policy))
        {
            var routes = new (string Name, CallToolResult Result)[]
            {
                ("inspect", await tools.Inspect(big)),
                ("read", await tools.Read(big, ranges: [new RangeSelection(null, "A1")])),
                ("search", await tools.Search(big, "k1")),
                ("find_rows", await tools.FindRows(big, ["csv"], "Key", "k1", ["Value"])),
                ("compare", await tools.Compare(big, small, new RangeSelection(null, "A1"), new RangeSelection(null, "A1"))),
                ("create_working_copy", await tools.CreateWorkingCopy(book, Path.Combine(root, "inproc-copy.xlsx"), Revision(book))),
                ("edit_workbook", await tools.EditWorkbook(book, Path.Combine(root, "inproc-edit.xlsx"), Revision(book), new WorkbookInput([]))),
            };
            foreach (var (name, result) in routes)
            {
                var (code, message, action) = Problem(result);
                Check(code == "source_limit" && message.Contains("1000 bytes", StringComparison.Ordinal) && message.Contains("cannot ask", StringComparison.Ordinal) && action.Contains("--max-source-bytes", StringComparison.Ordinal), $"in-process {name} refuses an unconfirmed large file, naming the limit ({code}: {message})");
            }
            Check(!File.Exists(Path.Combine(root, "inproc-copy.xlsx")) && !File.Exists(Path.Combine(root, "inproc-edit.xlsx")), "refused writes create nothing");
            Check(Problem(await tools.Inspect(small)).Code == "", "a file within the limit is read without asking");
            try { using var target = new RevisionTarget(book, Revision(book), policy); throw new InvalidOperationException("FAIL: same-copy target accepted an unconfirmed large file"); }
            catch (FoliraException e) when (e.Code == "source_limit") { Check(true, "the same-copy revision target refuses an unconfirmed large file"); }
            policy.LargeFiles.HardRead = new FileInfo(big).Length - 1;
            var (ceilingCode, ceilingMessage, _) = Problem(await tools.Inspect(big));
            Check(ceilingCode == "source_limit" && ceilingMessage.Contains("even with confirmation", StringComparison.Ordinal), "in process, a file above the read ceiling names the ceiling: " + ceilingMessage);
        }

        // A client without elicitation: refused with text (a); capabilities says it cannot ask.
        var start = Office.StartInfo("serve", "--root", root, "--max-source-bytes", "1000");
        await using (var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira large file, no elicitation", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" } })))
        {
            var limits = Data(await client.CallToolAsync("capabilities", new Dictionary<string, object?>())).GetProperty("limits");
            Check(limits.GetProperty("sourceBytes").GetInt64() == limit && limits.GetProperty("sourceHardBytesRead").GetInt64() == LargeFiles.ReadCeiling && limits.GetProperty("sourceHardBytesProcess").GetInt64() == LargeFiles.ProcessCeiling
                && limits.GetProperty("largeFileConfirmation").GetString() == "unavailable", "capabilities: ask-above limit, default ceilings, confirmation unavailable without elicitation: " + limits);
            var (code, message, action) = Problem(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = big, ["ranges"] = new[] { new { range = "A1" } } }));
            Check(code == "source_limit" && message.Contains("cannot ask", StringComparison.Ordinal) && message.Contains("1000 bytes", StringComparison.Ordinal) && action.Contains("raise --max-source-bytes", StringComparison.Ordinal), "a client that cannot ask gets text (a): " + message + " " + action);
        }

        // A client with elicitation; the handler's answer is switched per step and every question counted.
        int questions = 0;
        var messages = new List<string>();
        string answer = "decline";
        int delay = 0;
        var serve = Office.StartInfo("serve", "--root", root, "--max-source-bytes", "1000");
        var options = new McpClientOptions
        {
            Capabilities = new ClientCapabilities { Elicitation = new ElicitationCapability { Form = new() } },
            Handlers = new McpClientHandlers
            {
                ElicitationHandler = async (request, ct) =>
                {
                    Interlocked.Increment(ref questions);
                    lock (messages) messages.Add(request?.Message ?? "");
                    if (delay > 0) await Task.Delay(delay, ct);
                    return answer switch
                    {
                        "accept" => new ElicitResult { Action = "accept", Content = new Dictionary<string, JsonElement> { ["proceed"] = JsonSerializer.SerializeToElement(true) } },
                        "acceptFalse" => new ElicitResult { Action = "accept", Content = new Dictionary<string, JsonElement> { ["proceed"] = JsonSerializer.SerializeToElement(false) } },
                        "cancel" => new ElicitResult { Action = "cancel" },
                        _ => new ElicitResult { Action = "decline" },
                    };
                },
            },
        };
        await using (var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira large file, elicitation", Command = serve.FileName, Arguments = serve.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1", [LargeFiles.TestCeilingsVariable] = FormattableString.Invariant($"{readCeiling},{processCeiling}") } }), options))
        {
            Task<CallToolResult> Call(string tool, Dictionary<string, object?> arguments) => client.CallToolAsync(tool, arguments).AsTask();
            Dictionary<string, object?> ReadArgs(string path, string range = "A1:B3", int pageSize = 100, string? continuation = null) => new() { ["path"] = path, ["ranges"] = new[] { new { range } }, ["pageSize"] = pageSize, ["continuation"] = continuation };
            var limits = Data(await Call("capabilities", [])).GetProperty("limits");
            Check(limits.GetProperty("largeFileConfirmation").GetString() == "available" && limits.GetProperty("sourceHardBytesRead").GetInt64() == readCeiling && limits.GetProperty("sourceHardBytesProcess").GetInt64() == processCeiling, "capabilities: confirmation available with elicitation; lowered ceilings reported: " + limits);
            Check(Problem(await Call("read", ReadArgs(small))).Code == "" && questions == 0, "a file within the limit is read without a question");

            var (code, message, action) = Problem(await Call("read", ReadArgs(big)));
            Check(code == "source_limit" && message.Contains("The user declined", StringComparison.Ordinal) && message.Contains("big.csv", StringComparison.Ordinal) && action.StartsWith("Do not retry this file unless the user asks", StringComparison.Ordinal) && questions == 1, $"a declined question refuses with text (b), no data ({questions} questions): {message} {action}");
            Console.WriteLine("MEASURE: declined refusal: " + message + " | " + action);
            string readQuestion = messages[0];
            Check(readQuestion.Contains("big.csv", StringComparison.Ordinal) && readQuestion.Contains(" KB", StringComparison.Ordinal) && readQuestion.Contains("read reads the whole file", StringComparison.Ordinal) && readQuestion.Contains("may take a long time", StringComparison.Ordinal), "the read question names the file, its size, the tool and the risk: " + readQuestion);
            Console.WriteLine("MEASURE: read question: " + readQuestion);
            answer = "cancel";
            (code, message, _) = Problem(await Call("inspect", new() { ["path"] = big }));
            Check(code == "source_limit" && message.Contains("did not confirm", StringComparison.Ordinal) && questions == 2, "a dismissed question refuses too, and a decline was not remembered: " + message);
            answer = "acceptFalse";
            (code, message, _) = Problem(await Call("inspect", new() { ["path"] = big }));
            Check(code == "source_limit" && message.Contains("declined", StringComparison.Ordinal) && questions == 3, "accept without proceed=true is a decline: " + message);

            answer = "accept";
            var first = await Call("read", ReadArgs(big, pageSize: 1));
            Check(first.IsError != true && questions == 4, $"an accepted question lets the read run ({questions} questions)");
            string? next = Data(first).GetProperty("result").GetProperty("pagination").Next();
            var second = await Call("read", ReadArgs(big, pageSize: 1, continuation: next));
            var again = await Call("search", new() { ["path"] = big, ["query"] = "k399" });
            Check(second.IsError != true && again.IsError != true && questions == 4, $"the continuation and a follow-up call on the approved file are not asked again ({questions} questions)");

            // Concurrent calls for one file share one question.
            delay = 500;
            var parallel = await Task.WhenAll(Call("inspect", new() { ["path"] = other }), Call("read", ReadArgs(other)), Call("search", new() { ["path"] = other, ["query"] = "k1" }));
            delay = 0;
            Check(parallel.All(r => r.IsError != true) && questions == 5, $"three concurrent calls for one large file share one question ({questions} questions)");

            // A rewritten file is a new identity: asked again, even with the same length.
            File.SetLastWriteTimeUtc(big, File.GetLastWriteTimeUtc(big).AddMinutes(1));
            Check((await Call("inspect", new() { ["path"] = big })).IsError != true && questions == 6, $"a file with a new last-write time is asked about again ({questions} questions)");
            File.AppendAllText(big, "k401,v401\n");
            Check((await Call("inspect", new() { ["path"] = big })).IsError != true && questions == 7, $"a file with a new length is asked about again ({questions} questions)");

            // A tool that copies the file asks with the processing wording; a read approval does not cover it.
            var copy = await Call("create_working_copy", new() { ["path"] = book, ["outputPath"] = Path.Combine(root, "approved-copy.xlsx"), ["expectedRevision"] = Revision(book) });
            string processQuestion = messages[^1];
            Check(copy.IsError != true && questions == 8 && processQuestion.Contains("create_working_copy copies and loads the file", StringComparison.Ordinal) && processQuestion.Contains("memory and disk", StringComparison.Ordinal), $"a write tool asks with the processing wording ({questions} questions): " + processQuestion);
            Console.WriteLine("MEASURE: process question: " + processQuestion);
            Check(File.ReadAllBytes(book).SequenceEqual(File.ReadAllBytes(Path.Combine(root, "approved-copy.xlsx"))), "the approved copy is byte-identical");
            Check((await Call("inspect", new() { ["path"] = book })).IsError != true && questions == 8, "a processing approval covers reading the same file");
            Check((await Call("create_working_copy", new() { ["path"] = big.Replace(".csv", ".xlsx"), ["outputPath"] = Path.Combine(root, "none.xlsx"), ["expectedRevision"] = Revision(book) })).IsError == true && questions == 8, "a missing source is refused by the tool without a question");

            // Above the hard ceilings: refused without asking, naming the ceiling.
            (code, message, _) = Problem(await Call("inspect", new() { ["path"] = huge }));
            Check(code == "source_limit" && message.Contains(readCeiling.ToString(CultureInfo.InvariantCulture) + " bytes", StringComparison.Ordinal) && questions == 8, "a file above the read ceiling is refused without a question: " + message);
            (code, message, _) = Problem(await Call("create_working_copy", new() { ["path"] = junk, ["outputPath"] = Path.Combine(root, "junk-copy.xlsx"), ["expectedRevision"] = "sha256:00" }));
            Check(code == "source_limit" && message.Contains(processCeiling.ToString(CultureInfo.InvariantCulture) + " bytes", StringComparison.Ordinal) && questions == 8, "a file above the processing ceiling is refused without a question: " + message);
        }
    }
}
