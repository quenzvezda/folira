using System.Diagnostics;
using System.Text.Json;
using ModelContextProtocol;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static partial class ReadingVerification
{
    static (string? Code, string Message) Refusal(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError != true) return (null, "");
        var error = doc.RootElement.GetProperty("error");
        return (error.GetProperty("code").GetString(), error.GetProperty("message").GetString() ?? "");
    }

    static void Refused(CallToolResult result, string label, params string[] named)
    {
        var (code, message) = Refusal(result);
        Check(code == "invalid_input" && named.All(message.Contains), $"{label} is refused with invalid_input naming {string.Join(" and ", named)}: {message}");
    }

    // The merged read tools over the real protocol: each file type reaches its reader, and an
    // argument of the other file type (or of another part) is refused, never ignored.
    static async Task MergedToolsAsync(McpClient client, string directory, string x, string w)
    {
        Task<CallToolResult> Call(string tool, params (string Key, object? Value)[] arguments) =>
            client.CallToolAsync(tool, arguments.ToDictionary(a => a.Key, a => a.Value)).AsTask();

        // inspect: worksheets for a workbook, the heading outline for a Word document.
        var sheets = Items(await Call("inspect", ("path", x)));
        Check(sheets.EnumerateArray().Any(i => i.TryGetProperty("sheet", out var s) && s.GetString() == "Data"), "inspect lists workbook worksheets");
        var outline = Items(await Call("inspect", ("path", w)));
        Check(outline[0].TryGetProperty("headingCount", out _), "inspect returns the Word heading outline");
        Refused(await Call("inspect", ("path", w), ("detail", "structures")), "inspect detail on a Word document", "detail", "Word document (.docx)");
        Refused(await Call("inspect", ("path", x), ("maxLevel", 2)), "inspect maxLevel on a workbook", "maxLevel", "workbook (.xlsx)");

        // read: ranges and comments of a workbook; body and related parts of a Word document.
        var rows = Items(await Call("read", ("path", x), ("ranges", new[] { new RangeSelection("Data", "A1:B2") })));
        Check(rows.GetArrayLength() == 2 && rows[0].TryGetProperty("values", out _), "read returns workbook ranges in the table default");
        var comments = Items(await Call("read", ("path", x), ("part", "comments"), ("sheet", "Data")));
        Check(comments.GetRawText().Contains("Threaded synthetic text"), "read part=comments returns workbook notes and threads");
        var body = Items(await Call("read", ("path", w), ("count", 3)));
        Check(body.GetArrayLength() is > 0 and <= 3 && body[0].GetProperty("locator").GetString()!.StartsWith("word/document.xml#body/block/", StringComparison.Ordinal), "read returns Word body blocks");
        Check(Result(await Call("read", ("path", w), ("part", "related"))).GetProperty("result").TryGetProperty("items", out _), "read part=related reads Word parts outside the body");
        Refused(await Call("read", ("path", x), ("ranges", new[] { new RangeSelection("Data", "A1") }), ("startBlock", 5)), "read startBlock on a workbook", "startBlock", "workbook (.xlsx)");
        Refused(await Call("read", ("path", x), ("ranges", new[] { new RangeSelection("Data", "A1") }), ("includeRuns", true)), "read includeRuns on a workbook", "includeRuns", "workbook (.xlsx)");
        Refused(await Call("read", ("path", w), ("ranges", new[] { new RangeSelection("Data", "A1") })), "read ranges on a Word document", "ranges", "Word document (.docx)");
        Refused(await Call("read", ("path", w), ("format", "compact")), "read format on a Word document", "format", "Word document (.docx)");
        Refused(await Call("read", ("path", w), ("part", "comments"), ("startBlock", 2)), "read startBlock with a Word non-body part", "startBlock", "part=comments");
        Refused(await Call("read", ("path", x), ("part", "headers")), "read part=headers on a workbook", "part=headers", "workbook (.xlsx)");
        Refused(await Call("read", ("path", x), ("part", "comments"), ("sheet", "Data"), ("skipBlanks", true)), "read skipBlanks with workbook comments", "skipBlanks", "part=comments");
        Refused(await Call("read", ("path", x)), "read of a workbook without ranges", "ranges");
        Refused(await Call("read", ("path", x), ("ranges", new[] { new { range = "A1" } })), "a range without sheet in a workbook with several worksheets", "sheet", "worksheets");
        await DefaultSheetAsync(Call, x, w);

        // A single-worksheet workbook lets a selection omit its sheet.
        string single = Path.Combine(directory, "single-sheet");
        Fixture.Create(single, 10);
        string book = Path.Combine(single, "synthetic.xlsx");
        var implicitSheet = await Call("read", ("path", book), ("ranges", new[] { new { range = "A2" } }));
        Check(Items(implicitSheet)[0].GetRawText().Contains("ITEM-000001") && Result(implicitSheet).GetProperty("result").GetProperty("metadata").GetRawText().Contains("sheet1.xml"),
            "a range without sheet reads the only worksheet");
        Check(Items(await Call("read", ("path", book), ("sheet", "Data"), ("ranges", new[] { new { range = "A2" } }))).GetRawText() == Items(implicitSheet).GetRawText(), "a top-level sheet may name the only worksheet");
        var onlyRows = new[] { new { range = "A1:A3" } };
        string onlyNext = Result(await Call("read", ("path", book), ("sheet", "Data"), ("ranges", onlyRows), ("pageSize", 1))).GetProperty("result").GetProperty("pagination").Next()!;
        Check(Refusal(await Call("read", ("path", book), ("ranges", onlyRows), ("pageSize", 1), ("continuation", onlyNext))).Code == "invalid_cursor", "a continuation does not accept dropping the sheet name, even with one worksheet");
        Check(Items(await Call("read", ("path", book), ("part", "comments"))).GetArrayLength() == 0, "workbook comments without sheet read the only worksheet");
        Check(Items(await Call("compare", ("leftPath", book), ("rightPath", book), ("left", new { range = "A1:B3" }), ("right", new { range = "A1:B3" }))).GetArrayLength() == 0, "compare accepts ranges without sheet in single-sheet workbooks");

        // search: cell values of a workbook, paragraph text of a Word document.
        var cellMatches = Items(await Call("search", ("path", x), ("query", "avery")));
        Check(cellMatches[0].GetProperty("matchCount").GetInt32() >= 1, "search finds workbook cell values case-insensitively by default");
        string wordText = body.EnumerateArray().Select(b => b.TryGetProperty("text", out var t) ? t.GetString() : null).First(t => !string.IsNullOrWhiteSpace(t))!;
        string probe = wordText.Trim()[..Math.Min(5, wordText.Trim().Length)];
        var wordMatches = Items(await Call("search", ("path", w), ("query", probe.ToUpperInvariant())));
        Check(wordMatches[0].GetProperty("matchCount").GetInt32() >= 1, "search finds Word paragraph text with the shared containsCaseInsensitive default");
        if (probe.ToUpperInvariant() != probe)
            Check(Items(await Call("search", ("path", w), ("query", probe.ToUpperInvariant()), ("match", "contains")))[0].GetProperty("matchCount").GetInt32() == 0, "search match=contains is case-sensitive for Word");
        Refused(await Call("search", ("path", w), ("query", "x"), ("match", "exact")), "search match=exact on a Word document", "match=exact", "Word document (.docx)");
        Refused(await Call("search", ("path", w), ("query", "x"), ("sheets", new[] { "Data" })), "search sheets on a Word document", "sheets", "Word document (.docx)");
        Refused(await Call("search", ("path", w), ("query", "x"), ("contextCells", 2)), "search contextCells on a Word document", "contextCells", "Word document (.docx)");
        Refused(await Call("search", ("path", x), ("query", "x"), ("scope", "all")), "search scope on a workbook", "scope", "workbook (.xlsx)");

        // find_rows reads workbooks only.
        Refused(await Call("find_rows", ("path", w), ("sheets", new[] { "Data" }), ("keyHeader", "Key"), ("key", "x"), ("columns", new[] { "Owner" })), "find_rows on a Word document", "find_rows", "Word document (.docx)");

        // compare: two files of one type.
        Check(Items(await Call("compare", ("leftPath", w), ("rightPath", w))).GetArrayLength() == 0, "compare of a Word document with itself finds no differences");
        Check(Result(await Call("compare", ("leftPath", x), ("rightPath", x), ("left", new RangeSelection("Data", "A1:B2")), ("right", new RangeSelection("Data", "A1:B2")))).GetProperty("result").GetProperty("items").GetArrayLength() == 0, "compare of a workbook range with itself finds no differences");
        Refused(await Call("compare", ("leftPath", x), ("rightPath", w), ("left", new RangeSelection("Data", "A1"))), "compare across file types", "same type");
        Refused(await Call("compare", ("leftPath", w), ("rightPath", w), ("mode", "raw")), "compare mode on Word documents", "mode", "Word document (.docx)");
        Refused(await Call("compare", ("leftPath", x), ("rightPath", x), ("left", new RangeSelection("Data", "A1")), ("right", new RangeSelection("Data", "A1")), ("count", 5)), "compare count on workbooks", "count", "workbook (.xlsx)");
        Refused(await Call("compare", ("leftPath", x), ("rightPath", x)), "compare of workbooks without ranges", "left and right");

        // An unsupported extension keeps its precise refusal.
        string text = Path.Combine(directory, "notes.txt");
        File.WriteAllText(text, "synthetic");
        Check(Refusal(await Call("read", ("path", text))).Code == "unsupported_format", "read refuses an unsupported file type with unsupported_format");
    }

    // read with a top-level sheet: the worksheet of every range that names none. The workbook has
    // several worksheets, so a range without any sheet is refused.
    static async Task DefaultSheetAsync(Func<string, (string Key, object? Value)[], Task<CallToolResult>> call, string x, string w)
    {
        Task<CallToolResult> Read(params (string Key, object? Value)[] arguments) => call("read", [("path", x), .. arguments]);
        static string Body(CallToolResult result) => Result(result).GetProperty("result").GetRawText();
        object[] named = [new { sheet = "Data", range = "A1:B2" }, new { sheet = "Data", range = "A3:C3" }];
        object[] unnamed = [new { range = "A1:B2" }, new { range = "A3:C3" }];
        object[] mixed = [new { sheet = "Data", range = "A1:B2" }, new { range = "A3:C3" }];
        foreach (string format in new[] { "table", "compact", "detailed" })
        {
            string expected = Body(await Read(("ranges", named), ("format", format)));
            Check(Body(await Read(("sheet", "Data"), ("ranges", unnamed), ("format", format))) == expected, $"a top-level sheet is the worksheet of ranges that name none ({format})");
            Check(Body(await Read(("sheet", "Data"), ("ranges", named), ("format", format))) == expected, $"a top-level sheet may repeat the worksheet of the ranges ({format})");
            Check(Body(await Read(("sheet", "Data"), ("ranges", mixed), ("format", format))) == expected, $"a top-level sheet completes only the ranges that need it ({format})");
        }
        Check(Body(await Read(("sheet", "Shifted"), ("ranges", new[] { new { range = "B4:D5" } }))) == Body(await Read(("ranges", new[] { new { sheet = "Shifted", range = "B4:D5" } }))), "a top-level sheet reads a worksheet other than the first");

        // Two different worksheets are refused, never chosen between; names are case-sensitive.
        Refused(await Read(("sheet", "Data"), ("ranges", new object[] { new { range = "A1" }, new { sheet = "Shifted", range = "B4" } })), "a range of another worksheet than the top-level sheet", "\"Data\"", "ranges[1].sheet \"Shifted\"");
        Refused(await Read(("sheet", "data"), ("ranges", new[] { new { sheet = "Data", range = "A1" } })), "a top-level sheet that differs in case from the range", "\"data\"", "\"Data\"");
        Check(Action(await Read(("sheet", "Data"), ("ranges", new[] { new { sheet = "Shifted", range = "B4" } }))).Contains("Omit the top-level sheet", StringComparison.Ordinal), "the refusal of two worksheets says how to fix it");

        // No implicit whole-sheet read.
        foreach (var (without, label) in new[] { (await Read(("sheet", "Data")), "no ranges"), (await Read(("sheet", "Data"), ("ranges", Array.Empty<object>())), "empty ranges") })
        {
            Refused(without, $"a top-level sheet with {label}", "ranges is required", "\"Data\"");
            Check(Action(without) is var action && action.Contains("sheet \"Data\"", StringComparison.Ordinal) && action.Contains("ranges:[{range:\"A1:D60\"}]", StringComparison.Ordinal) && action.Contains("inspect", StringComparison.Ordinal), $"a top-level sheet with {label} gets an example and the inspect hint: {action}");
        }
        var missing = Refusal(await Read(("sheet", "Sheet1"), ("ranges", new[] { new { range = "A1" } })));
        Check(missing.Code == "sheet_not_found" && missing.Message.Contains("\"Sheet1\"", StringComparison.Ordinal) && missing.Message.Contains("\"Data\"", StringComparison.Ordinal), "an unknown top-level sheet is sheet_not_found listing the worksheets: " + missing.Message);

        // A continuation is bound to the resulting ranges, wherever the worksheet was named.
        var first = Result(await Read(("sheet", "Data"), ("ranges", unnamed), ("pageSize", 1))).GetProperty("result").GetProperty("pagination");
        string next = first.Next()!;
        string second = Body(await Read(("sheet", "Data"), ("ranges", unnamed), ("pageSize", 1), ("continuation", next)));
        Check(second.Contains("\"offset\":1", StringComparison.Ordinal), "a read with a top-level sheet continues with the same arguments");
        Check(Body(await Read(("ranges", named), ("pageSize", 1), ("continuation", next))) == second && Body(await Read(("sheet", "Data"), ("ranges", mixed), ("pageSize", 1), ("continuation", next))) == second, "the continuation accepts the same worksheet named in the ranges or in both places");
        Check(Refusal(await Read(("sheet", "Shifted"), ("ranges", unnamed), ("pageSize", 1), ("continuation", next))).Code == "invalid_cursor", "the continuation refuses another top-level sheet");
        Check(Refusal(await Read(("ranges", unnamed), ("pageSize", 1), ("continuation", next))).Code is "invalid_cursor" or "invalid_input", "the continuation refuses ranges without any sheet");

        // The caller's array and selections stay as they were.
        using var tools = new Tools(new FilePolicy([Path.GetDirectoryName(x)!]));
        RangeSelection only = new(null, "A1:B2");
        RangeSelection[] own = [only];
        Check(Items(await tools.Read(x, ranges: own, sheet: "Data")).GetArrayLength() == 2 && ReferenceEquals(own[0], only) && only.Sheet is null, "a top-level sheet does not change the caller's ranges");

        // sheet still selects the worksheet of part=comments, which takes no ranges, and does not apply to Word.
        Refused(await Read(("part", "comments"), ("sheet", "Data"), ("ranges", unnamed)), "read ranges with workbook comments", "ranges", "part=comments");
        Refused(await call("read", [("path", w), ("sheet", "Data")]), "read sheet on a Word document", "sheet", "Word document (.docx)");
    }

    static string Action(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        return doc.RootElement.GetProperty("error").GetProperty("action").GetString() ?? "";
    }

    // serve --toolsets: only enabled tools are listed and callable, the instructions name no
    // other tool, capabilities reports the sets, config echoes the option, bad values stop startup.
    static async Task ToolsetsAsync(string directory, string x)
    {
        static async Task<McpClient> Start(string directory, params string[] toolsets)
        {
            var info = Office.StartInfo(["serve", "--root", directory, .. toolsets]);
            return await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira toolsets test", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        }
        string[] readSet = ["inspect", "read", "search", "find_rows", "summarize", "compare", "read_word_image", "read_workbook_image"];
        string[] allTools = [.. Toolsets.Methods().Select(m => m.Name).Where(t => t != Toolsets.HistoryTool)];
        // Every one of the 31 non-empty subsets: instructions within the cap, naming no tool of a disabled set.
        var leaks = new List<string>();
        for (int mask = 1; mask < 1 << Toolsets.All.Length; mask++)
        {
            string[] enabled = Toolsets.All.Where((_, i) => (mask & 1 << i) != 0).ToArray();
            string guide = ServerGuide.For(enabled);
            if (guide.Length > ServerGuide.MaxLength) leaks.Add(string.Join(",", enabled) + " too long");
            leaks.AddRange(allTools.Where(t => !enabled.Contains(Toolsets.Of(t)) && System.Text.RegularExpressions.Regex.IsMatch(guide, $@"(?<![\w-]){t}(?![\w-])")).Select(t => string.Join(",", enabled) + " names " + t));
        }
        Check(leaks.Count == 0, "instructions of every tool-set subset stay within the cap and name no disabled tool " + string.Join("; ", leaks));
        await using (var all = await Start(directory))
        {
            var list = await all.ListToolsAsync();
            Check(list.Count == 30 && list.Select(t => t.Name).Order(StringComparer.Ordinal).SequenceEqual(allTools.Order(StringComparer.Ordinal)) && Toolsets.All.All(set => allTools.Any(t => Toolsets.Of(t) == set)), $"the default server lists all 30 tools of the five tool sets ({list.Count} tools)");
            Check(all.ServerInstructions == ServerGuide.Instructions && !ServerGuide.Instructions.Contains(Toolsets.HistoryTool, StringComparison.Ordinal), "the default server sends the full instructions; without a history they do not name its tool");
        }
        await using (var reader = await Start(directory, "--toolsets", "read"))
        {
            var list = await reader.ListToolsAsync();
            Check(list.Select(t => t.Name).Order(StringComparer.Ordinal).SequenceEqual(readSet.Order(StringComparer.Ordinal)), "--toolsets read lists exactly the eight read tools: " + string.Join(", ", list.Select(t => t.Name)));
            string instructions = reader.ServerInstructions ?? "";
            string[] mentioned = allTools.Where(t => !readSet.Contains(t) && instructions.Contains(t, StringComparison.Ordinal)).ToArray();
            Check(mentioned.Length == 0 && instructions.Contains("inspect") && instructions == ServerGuide.For([Toolsets.Read]), "read-only instructions name no disabled tool " + string.Join(", ", mentioned));
            Check(Items(await reader.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = x })).GetArrayLength() > 0, "an enabled tool works in a reduced tool set");
            foreach (string disabled in new[] { "edit_workbook", "capabilities", "render_pages" })
            {
                bool refused;
                try { refused = (await reader.CallToolAsync(disabled, new Dictionary<string, object?> { ["path"] = x })).IsError == true; }
                catch (McpException) { refused = true; }
                Check(refused, $"disabled tool {disabled} cannot be called");
            }
        }
        await using (var support = await Start(directory, "--toolsets", " support , read"))
        {
            var caps = await support.CallToolAsync("capabilities", new Dictionary<string, object?>());
            using var doc = JsonDocument.Parse(caps.Content.OfType<TextContentBlock>().First().Text);
            Check(doc.RootElement.GetProperty("data").GetProperty("toolsets").EnumerateArray().Select(e => e.GetString()).SequenceEqual(["read", "support"]), "capabilities reports the enabled tool sets in canonical order");
            Check((support.ServerInstructions ?? "").Contains("report_issue") && !(support.ServerInstructions ?? "").Contains("create_working_copy"), "instructions follow the enabled sets");
        }
        foreach (string[] bad in new[] { new[] { "--toolsets", "read,bogus" }, ["--toolsets", ""], ["--toolsets", "read,"], ["--toolsets"], ["--toolsets", "read", "--toolsets", "write"] })
        {
            var info = Office.StartInfo(["serve", "--root", directory, .. bad]);
            using var process = Process.Start(info)!;
            string error = await process.StandardError.ReadToEndAsync();
            Check(process.WaitForExit(30000) && process.ExitCode == 1 && error.Contains("invalid_toolsets") && error.Contains("read, write, native, render, support"), $"serve {string.Join(' ', bad)} stops with a clear startup error");
        }
        var config = Office.StartInfo("config", "--toolsets", "render,read", "--root", directory);
        using (var process = Process.Start(config)!)
        {
            string output = await process.StandardOutput.ReadToEndAsync();
            process.WaitForExit();
            using var descriptor = JsonDocument.Parse(output);
            string[] args = descriptor.RootElement.GetProperty("args").EnumerateArray().Select(a => a.GetString()!).ToArray();
            Check(process.ExitCode == 0 && args.Take(3).SequenceEqual(["serve", "--toolsets", "read,render"]) && descriptor.RootElement.GetProperty("toolsets").GetArrayLength() == 2, "config accepts --toolsets and emits it in the serve arguments: " + string.Join(' ', args));
        }
        var unknownConfig = Office.StartInfo("config", "--toolsets", "everything");
        using (var process = Process.Start(unknownConfig)!)
        {
            string error = await process.StandardError.ReadToEndAsync();
            process.WaitForExit();
            Check(process.ExitCode == 1 && error.Contains("invalid_toolsets"), "config refuses an unknown tool set");
        }
    }
}
