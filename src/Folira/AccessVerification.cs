using System.Security.Cryptography;
using System.Text.Json;
using System.Globalization;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Client;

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
        await using (var client = await McpClient.CreateAsync(new StdioClientTransport(new StdioClientTransportOptions { Name = "Folira broad-default access", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_ROOTS"] = "", ["FOLIRA_DISABLE_OFFICE"] = "1" } })))
        {
            var caps = Data(await client.CallToolAsync("capabilities", new Dictionary<string, object?>()));
            Check(caps.GetProperty("fileAccess").GetProperty("mode").GetString() == "local", "actual stdio no-root defaults local");
            Check(caps.GetProperty("limits").GetProperty("sourceBytes").GetInt64() == Contract.DefaultMaxSourceBytes, "actual stdio advertises default source limit");
            Data(await client.CallToolAsync("read_ranges", new Dictionary<string, object?> { ["path"] = source, ["ranges"] = new[] { new RangeSelection("Data", "A1:B2") } }));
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
        Refused(() => { using var target = new RevisionTarget(oversized, revision, limit); }, "invalid_document");
        var sizedStart = Office.StartInfo("serve", "--root", a, "--max-source-bytes", limitArgument);
        await using (var client = await McpClient.CreateAsync(new StdioClientTransport(new StdioClientTransportOptions { Name = "Folira configured source limit", Command = sizedStart.FileName, Arguments = sizedStart.ArgumentList.ToArray() })))
        {
            var caps = Data(await client.CallToolAsync("capabilities", new Dictionary<string, object?>()));
            Check(caps.GetProperty("limits").GetProperty("sourceBytes").GetInt64() == limit, "actual stdio advertises configured source limit");
            Data(await client.CallToolAsync("inspect_workbook", new Dictionary<string, object?> { ["path"] = source }));
            var refused = await client.CallToolAsync("inspect_workbook", new Dictionary<string, object?> { ["path"] = oversized });
            Error(refused, "invalid_document");
            using var problem = JsonDocument.Parse(refused.Content.OfType<TextContentBlock>().First().Text);
            Check(problem.RootElement.GetProperty("error").GetProperty("message").GetString()!.Contains(limitArgument + " bytes", StringComparison.Ordinal), "oversized source error reports configured limit");
        }
        await File.WriteAllTextAsync(Path.Combine(directory, "access.json"), JsonSerializer.Serialize(new { status = "pass", localDefault = true, denyPrecedence = true, emptyRestrictedRefused = true, crossFolderCopyCompare = true, renderRetrieveSeparateCache = true, legacyRoot = true, uncAndReparse = "UNC rejected; existing reparse guards unchanged; no OneDrive hydration" }, Program.Json));
    }
}
