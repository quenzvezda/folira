using System.Diagnostics;
using System.IO.Compression;
using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// html-test: HTML read as a document without Office (HtmlConversion), whatever its extension
// (.htm, .html, or a web export saved as .xls/.xlsb/.doc); OpenXML packages under legacy names
// read directly; content sniffing and its refusals; the parser's mapping (headings, lists, tables
// with merged and nested cells, runs, links, images), what is never fetched or opened, bounds,
// the snapshot cache, and a large synthetic export through a real server. Office stays disabled
// (FOLIRA_DISABLE_OFFICE=1) for the whole check. Synthetic fixtures only.
public static class HtmlVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static void Measure(string text) => Console.WriteLine("MEASURE: " + text);
    static JsonElement Envelope(CallToolResult value) { using var doc = JsonDocument.Parse(value.Content.OfType<TextContentBlock>().First().Text); return doc.RootElement.Clone(); }
    static JsonElement Data(CallToolResult value) { var e = Envelope(value); if (value.IsError == true) throw new InvalidOperationException(e.ToString()); return e.GetProperty("data"); }
    static JsonElement Items(CallToolResult value) => Data(value).GetProperty("result").GetProperty("items");
    static (string? Code, string Text) Problem(CallToolResult value)
    {
        if (value.IsError != true) return (null, "");
        var error = Envelope(value).GetProperty("error");
        return (error.GetProperty("code").GetString(), error.GetProperty("message").GetString() + " " + error.GetProperty("action").GetString());
    }
    static void Refused(CallToolResult value, string code, string label, params string[] named)
    {
        var (actual, text) = Problem(value);
        Check(actual == code && named.All(n => text.Contains(n, StringComparison.Ordinal)), $"{label}: {code} ({actual}: {text})");
    }
    static string Revision(string path) { using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite); return "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant(); }
    static string Format(JsonElement data) => data.GetProperty("source").TryGetProperty("contentFormat", out var f) ? f.GetString()! : "";

    // Every "text" value in document order, and in the lean read format every cell or cell
    // block given as a plain string inside rows or blocks.
    static List<string> Texts(JsonElement e)
    {
        var found = new List<string>();
        void Walk(JsonElement n, bool cells)
        {
            if (n.ValueKind == JsonValueKind.Object)
                foreach (var p in n.EnumerateObject())
                {
                    if (p.Name == "text" && p.Value.ValueKind == JsonValueKind.String) found.Add(p.Value.GetString()!);
                    else Walk(p.Value, p.Name is "rows" or "blocks");
                }
            else if (n.ValueKind == JsonValueKind.Array)
                foreach (var item in n.EnumerateArray()) Walk(item, cells);
            else if (cells && n.ValueKind == JsonValueKind.String)
                found.Add(n.GetString()!);
        }
        Walk(e, false);
        return found;
    }
    static IEnumerable<JsonElement> Objects(JsonElement e, string property)
    {
        if (e.ValueKind == JsonValueKind.Object)
        {
            if (e.TryGetProperty(property, out _)) yield return e;
            foreach (var p in e.EnumerateObject())
                foreach (var found in Objects(p.Value, property)) yield return found;
        }
        else if (e.ValueKind == JsonValueKind.Array)
            foreach (var item in e.EnumerateArray())
                foreach (var found in Objects(item, property)) yield return found;
    }

    static byte[] Png(string directory)
    {
        string path = Path.Combine(directory, "pixel-" + Guid.NewGuid().ToString("N") + ".png");
        WritingVerification.WriteColorFixture(path);
        byte[] bytes = File.ReadAllBytes(path);
        File.Delete(path);
        return bytes;
    }

    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh html evidence directory");
        Directory.CreateDirectory(directory);
        string files = Path.Combine(directory, "files");
        Directory.CreateDirectory(files);
        string? previous = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
        var policy = new FilePolicy([files]);
        var tools = new Tools(policy);
        try
        {
            await Mapping(tools, files);
            await Sheets(tools, files);
            await Sniffing(tools, files);
            await Robustness(tools, files, directory);
            await Bounds(tools, files);
        }
        finally
        {
            tools.Dispose();
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previous);
        }
        Check(policy.InternalDirectories.Length == 0, "shutdown deletes every HTML snapshot directory");
        await Large(directory);
    }

    // The document model of a web export saved as .xls, read by every read tool.
    static async Task Mapping(Tools tools, string files)
    {
        byte[] png = Png(files);
        string base64 = Convert.ToBase64String(png);
        // A declared type that is wrong (the bytes are PNG), a space after the comma and line breaks inside the payload.
        string dataUri = "data:image/jpg;base64, " + string.Join("\r\n", Enumerable.Range(0, (base64.Length + 75) / 76).Select(i => base64.Substring(i * 76, Math.Min(76, base64.Length - i * 76))));
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        int port = ((IPEndPoint)listener.LocalEndpoint).Port;
        string sibling = Path.Combine(files, "sibling.png");
        File.WriteAllBytes(sibling, png);
        string html = "\uFEFF<!DOCTYPE html>\r\n<html xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\">\r\n<head>\r\n"
            + "<meta http-equiv=Content-Type content=\"text/html; charset=utf-8\">\r\n<title>TITLE-TEXT</title>\r\n<style>p { color: red } /* STYLE-RULE */</style>\r\n"
            + "<script>var x = \"<p>SECRET-SCRIPT</p>\";</script>\r\n<link rel=stylesheet href=\"http://127.0.0.1:" + port + "/style.css\"><base href=\"http://127.0.0.1:" + port + "/\">\r\n"
            + "<!--[if gte mso 9]><xml><w:WordDocument><w:View>XML-ISLAND</w:View></w:WordDocument></xml><![endif]-->\r\n</head>\r\n<body lang=EN-US>\r\n"
            + "<h1>Synthetic Report</h1>\r\n"
            + "<p>Caf&eacute; &amp; Co &lt;tag&gt; &ldquo;quoted&rdquo; &mdash; 5&#8364; &#x41;&#66; &unknown; &copy 2026</p>\r\n"
            + "<p>&nbsp;</p>\r\n<p class=MsoNormal><o:p>&nbsp;</o:p></p>\r\n"
            + "<p>Line one<br>Line two</p>\r\n"
            + "<h2>Lists</h2>\r\n<ul><li>Apple<ul><li>Green apple<li>Red apple</ul><li>Banana</ul>\r\n<ol start=5><li>Fifth<li>Sixth</ol>\r\n<ol><li><p>First</p><li>Second</ol>\r\n"
            + "<h3>Code</h3>\r\n<pre>\r\n  indented\r\n    code &amp; more</pre>\r\n"
            + "<P CLASS=MsoNormal>Upper<o:p></o:p> case<o:p>&nbsp;</o:p></P>\r\n"
            + "<p>Para A<p>Para B\r\n<div>Div text <![if !supportLists]>REVEALED<![endif]> after</div>\r\n"
            + "<p><v:shape><v:textbox>VML-TEXT</v:textbox></v:shape>Visible <b>bold</b> <i>italic</i> <u>under</u> <a href=\"https://example.invalid/page\">link text</a> <a href=\"/relative/page\">relative link</a> x<sup>2</sup></p>\r\n"
            + "<table border=1>\r\n<thead><tr><th>Name<th>Value<th>Note</thead>\r\n<tbody>\r\n"
            + "<tr><td colspan=2>Span two</td><td rowspan='2'>Tall</td></tr>\r\n"
            + "<tr><td colspan = \"1\">A<td>B</tr>\r\n"
            + "<tr><td>Ragged only</tr>\r\n"
            + "<tr><td>Outer<table><tr><td>Inner one</td><td>Inner two</td></tr></table></td><td>x<td>y</tr>\r\n"
            + "</tbody></table>\r\n"
            + "<p>Image: <img src=\"" + dataUri + "\" alt=\"Pixel\"> remote <img src=\"http://127.0.0.1:" + port + "/x.png\" alt=\"Remote\"> relative <img src=\"sibling.png\"></p>\r\n"
            + "<iframe src=\"http://127.0.0.1:" + port + "/frame\">IFRAME-TEXT</iframe>\r\n"
            + "<h2>Closing</h2>\r\n"
            + "<p>Stray </td></tr> end tags and <unknown-tag attr>unknown</unknown-tag> &amp; <span>span text</span>\r\n"
            + "<!-- comment HIDDEN-COMMENT -->\r\n"
            + "<object data=\"http://127.0.0.1:" + port + "/object\"><param name=x>OBJECT-TEXT</object><svg><text>SVG-TEXT</text></svg>\r\n"
            + "<form><input value=\"INPUT-VALUE\"><select><option>OPTION-TEXT</select><button>BUTTON-TEXT</button><textarea>TEXTAREA-TEXT</textarea></form>\r\n"
            + "</body></html>\r\n";
        string xls = Path.Combine(files, "export.xls");
        await File.WriteAllTextAsync(xls, html, new UTF8Encoding(false));
        byte[] original = File.ReadAllBytes(xls);
        string revision = Revision(xls);

        long runs = HtmlConversion.Runs;
        JsonElement outline;
        // The relative image source names an existing sibling file, held exclusively: the
        // conversion never needs to open it.
        using (new FileStream(sibling, FileMode.Open, FileAccess.Read, FileShare.None))
            outline = Data(await tools.Inspect(xls));
        Check(Format(outline) == "html" && outline.GetProperty("source").GetProperty("revision").GetString() == revision && !outline.GetProperty("source").TryGetProperty("convertedFrom", out _),
            "inspect reads HTML saved as .xls as a document: contentFormat html, revision of the original: " + outline.GetProperty("source"));
        Check(HtmlConversion.Runs == runs + 1, "the first read converts the HTML once");
        var headings = outline.GetProperty("result").GetProperty("items").EnumerateArray().Where(i => i.TryGetProperty("level", out _)).Select(i => i.GetProperty("level").GetInt32() + ":" + i.GetProperty("text").GetString()).ToArray();
        Check(headings.SequenceEqual(["1:Synthetic Report", "2:Lists", "3:Code", "2:Closing"]), "h1..h6 become the Word-style outline: " + string.Join(", ", headings));
        Check(!listener.Pending(), "no connection reached the local listener named by img, link, base, iframe and object sources");

        var read = Data(await tools.Read(xls));
        var blocks = read.GetProperty("result").GetProperty("items");
        Check(HtmlConversion.Runs == runs + 1 && Format(read) == "html", "read is served from the cached snapshot without converting again");
        var texts = Texts(blocks);
        string all = string.Join("\n", texts);
        Check(new[] { "TITLE-TEXT", "STYLE-RULE", "SECRET-SCRIPT", "XML-ISLAND", "VML-TEXT", "HIDDEN-COMMENT", "OBJECT-TEXT", "SVG-TEXT", "INPUT-VALUE", "OPTION-TEXT", "BUTTON-TEXT", "TEXTAREA-TEXT", "IFRAME-TEXT" }.All(t => !all.Contains(t, StringComparison.Ordinal)),
            "title, style, script, conditional comments with the xml island, VML, comments, objects, svg and form controls add no text");
        Check(texts.Contains("Café & Co <tag> “quoted” — 5€ AB &unknown; © 2026"), "named, numeric and legacy entities decode; an unknown entity stays literal: " + texts.FirstOrDefault(t => t.StartsWith("Caf", StringComparison.Ordinal)));
        Check(!texts.Any(t => t.Trim().Length == 0 && t.Length > 0) && blocks.EnumerateArray().All(b => b.GetProperty("type").GetString() != "paragraph" || b.GetProperty("text").GetString()!.Length > 0),
            "&nbsp; and o:p paragraphs leave no empty-paragraph noise");
        Check(texts.Contains("Line one\nLine two"), "br is a line break inside the paragraph");
        Check(new[] { "- Apple", "  - Green apple", "  - Red apple", "- Banana", "5. Fifth", "6. Sixth", "1. First", "2. Second" }.All(texts.Contains), "list items carry literal markers, nested two spaces deeper, ordered from start");
        Check(texts.Contains("  indented\n    code & more"), "pre keeps spaces and line breaks (first newline dropped)");
        Check(texts.Contains("Upper case") && texts.Contains("Para A") && texts.Contains("Para B") && texts.Contains("Div text REVEALED after"),
            "uppercase tags, transparent o:p, implied paragraph ends and downlevel-revealed conditional content");
        Check(texts.Contains("Visible bold italic under link text relative link x2"), "inline formatting and links keep their visible text");
        Check(texts.Contains("Stray end tags and unknown & span text"), "stray end tags and unknown elements do not lose text");
        // Table structure with every row/cell locator: format detailed.
        var detailedBlocks = Items(await tools.Read(xls, format: "detailed"));
        var table = detailedBlocks.EnumerateArray().First(b => b.GetProperty("type").GetString() == "table");
        var rows = table.GetProperty("rows").EnumerateArray().Select(r => r.GetProperty("cells").EnumerateArray().ToArray()).ToArray();
        int Width(JsonElement[] row) => row.Sum(c => c.GetProperty("gridSpan").GetInt32());
        Check(rows.Length == 5 && rows.All(r => Width(r) == 3), "table rows are padded to one grid width: " + string.Join(",", rows.Select(Width)));
        Check(Texts(rows[0][0]).SequenceEqual(["Name"]) && rows[1][0].GetProperty("gridSpan").GetInt32() == 2 && Texts(rows[1][0]).SequenceEqual(["Span two"]),
            "th is cell text and colspan becomes gridSpan");
        Check(rows[1][1].GetProperty("verticalMerge").GetString() == "restart" && rows[2][2].GetProperty("verticalMerge").GetString() == "continue" && rows[2].SelectMany(Texts).SequenceEqual(["A", "B", ""]),
            "rowspan becomes vertical merge metadata (restart, then continue)");
        Check(Texts(rows[3][0]).SequenceEqual(["Ragged only"]) && rows[3].Length == 2 && rows[3][1].GetProperty("gridSpan").GetInt32() == 2, "a ragged row ends with one empty cell spanning the rest");
        var nested = rows[4][0].GetProperty("blocks").EnumerateArray().FirstOrDefault(b => b.GetProperty("type").GetString() == "table");
        Check(nested.ValueKind == JsonValueKind.Object && Texts(nested).SequenceEqual(["Inner one", "Inner two"]) && nested.GetProperty("rows")[0].GetProperty("cells")[1].GetProperty("locator").GetString()!.Contains("/cell/1/block/2/row/1/cell/2", StringComparison.Ordinal),
            "a nested table is a real table inside the cell, with resolvable locators");
        var images = Objects(blocks, "relationshipId").Where(i => i.TryGetProperty("supported", out _)).ToArray();
        Check(images.Length == 3 && images[0].GetProperty("supported").GetBoolean() && !images[1].GetProperty("supported").GetBoolean() && !images[2].GetProperty("supported").GetBoolean()
            && images[1].GetProperty("target").GetString() == $"http://127.0.0.1:{port}/x.png" && images[2].GetProperty("target").GetString() == "sibling.png"
            && images[1].GetProperty("reason").GetString()!.Contains("never fetched", StringComparison.Ordinal),
            "a data URI image is embedded; remote and relative sources are reported as linked, never fetched");
        var picture = await tools.ReadWordImage(xls, images[0].GetProperty("relationshipId").GetString()!, revision);
        var block = picture.Content.OfType<ImageContentBlock>().FirstOrDefault();
        Check(picture.IsError != true && block is not null && block.MimeType == "image/png" && block.DecodedData.ToArray().SequenceEqual(png),
            "read_word_image returns the original PNG bytes of a data URI declared as image/jpg");
        Refused(await tools.ReadWordImage(xls, images[1].GetProperty("relationshipId").GetString()!, revision), "unsupported_structure", "a remote image cannot be extracted");
        Check(!listener.Pending(), "still no connection after reading and extracting images");
        listener.Stop();

        var runsRead = Data(await tools.Read(xls, includeRuns: true)).GetProperty("result").GetProperty("items");
        var styled = Objects(runsRead, "runs").SelectMany(p => p.GetProperty("runs").EnumerateArray()).ToArray();
        bool Has(string text, string flag) => styled.Any(r => r.GetProperty("text").GetString()!.Trim() == text && r.TryGetProperty(flag, out _));
        Check(Has("bold", "bold") && Has("italic", "italic") && Has("under", "underline") && styled.Any(r => r.GetProperty("text").GetString() == "Name" && r.TryGetProperty("bold", out _)),
            "b, i, u and th map to run formatting: " + string.Join(" ", styled.Take(40).Select(r => r.GetRawText())));
        Check(styled.Any(r => r.GetProperty("text").GetString() == "link text" && r.TryGetProperty("hyperlink", out var h) && h.GetString() == "https://example.invalid/page")
            && styled.Any(r => r.GetProperty("text").GetString()!.Contains("relative link", StringComparison.Ordinal) && !r.TryGetProperty("hyperlink", out _)),
            "an absolute href becomes a hyperlink (never fetched); a relative one stays text");

        // Paging with continuation, identical to the single read.
        var paged = new List<string>();
        string? next = null;
        int pages = 0;
        do
        {
            var page = Data(await tools.Read(xls, pageSize: 3, continuation: next)).GetProperty("result");
            paged.AddRange(page.GetProperty("items").EnumerateArray().Select(i => i.GetRawText()));
            next = page.GetProperty("pagination").TryGetProperty("next", out var n) ? n.GetString() : null;
            pages++;
        }
        while (next is not null);
        Check(pages > 2 && paged.SequenceEqual(blocks.EnumerateArray().Select(i => i.GetRawText())), $"paging with continuation returns the same blocks ({pages} pages)");
        var window = Items(await tools.Read(xls, startBlock: 3, count: 2));
        Check(window.GetArrayLength() == 2 && window[0].GetProperty("locator").GetString() == "word/document.xml#body/block/3", "startBlock and count select blocks by locator");

        var found = Items(await tools.Search(xls, "green APPLE"));
        Check(found.EnumerateArray().Any(i => i.TryGetProperty("locator", out var l) && i.ToString().Contains("Green apple", StringComparison.Ordinal)), "search finds list text");
        var inCell = Items(await tools.Search(xls, "Inner two", match: "contains"));
        Check(inCell.ToString().Contains("/row/1/cell/2", StringComparison.Ordinal), "search finds text in a nested table cell with its cell locator");
        Check(!Items(await tools.Search(xls, "SECRET-SCRIPT")).ToString().Contains("block/", StringComparison.Ordinal), "search finds nothing of skipped script text");

        // compare: the same HTML as .doc; and a simple HTML page against a .docx of the same content.
        string doc = Path.Combine(files, "export.doc");
        File.Copy(xls, doc);
        Check(Items(await tools.Compare(xls, doc)).GetArrayLength() == 0, "compare of HTML saved as .xls and as .doc finds no differences");
        string simple = Path.Combine(files, "simple.htm"), simpleDocx = Path.Combine(files, "simple.docx");
        await File.WriteAllTextAsync(simple, "<h1>Plan</h1><p>Alpha paragraph.</p><table><tr><td>Key</td><td>Status</td></tr><tr><td>ITEM-1</td><td>Ready</td></tr></table><p>Last paragraph.</p>");
        Data(await tools.CreateWord(simpleDocx, new([new("heading", "Plan"), new("paragraph", "Alpha paragraph."), new("table", rows: [["Key", "Status"], ["ITEM-1", "Ready"]]), new("paragraph", "Last paragraph.")])));
        var difference = Data(await tools.Compare(simple, simpleDocx));
        Check(difference.GetProperty("result").GetProperty("items").GetArrayLength() == 0,
            "compare of an HTML page with a .docx of the same content finds no differences: " + difference.GetProperty("result").GetProperty("items"));

        string markdown = Path.Combine(files, "export.md");
        var exported = Data(await tools.ExportWordMarkdown(xls, markdown));
        string md = File.ReadAllText(markdown);
        Check(md.Contains("# Synthetic Report", StringComparison.Ordinal) && md.Contains("| **Name** | **Value** | **Note** |", StringComparison.Ordinal) && md.Contains("Green apple", StringComparison.Ordinal)
            && md.Contains("![Pixel](rId", StringComparison.Ordinal) && Format(exported) == "html", "export_word_markdown writes the HTML document as Markdown");

        // Workbook arguments choose the sheet view; mixed with document arguments they are refused
        // before anything is converted.
        Refused(await tools.Read(xls, ranges: [new("table1", "A1:B2")], startBlock: 2), "invalid_input", "ranges with startBlock on HTML", "startBlock", "the tables of an HTML document (.xls)", "do not mix both");
        Refused(await tools.Read(xls, sheet: "table1", part: "comments"), "invalid_input", "comments of an HTML table", "part=comments", "HTML");
        Refused(await tools.Read(xls, sheet: "table1"), "invalid_input", "a sheet without ranges on HTML", "ranges is required", "table1");
        Refused(await tools.Read(xls, skipBlanks: true), "invalid_input", "skipBlanks without ranges on HTML", "skipBlanks", "HTML document (.xls)");
        Refused(await tools.Inspect(xls, detail: "structures", maxLevel: 2), "invalid_input", "detail=structures with maxLevel on HTML", "maxLevel", "do not mix both");
        Refused(await tools.Search(xls, "Apple", sheets: ["table1"], scope: "all"), "invalid_input", "search sheets with scope on HTML", "scope", "do not mix both");
        Refused(await tools.FindRows(xls, ["table1"], "Name", "2026-01-01", ["Value"], keyType: "date"), "invalid_input", "find_rows keyType=date on HTML", "keyType=date", "never dates");
        Refused(await tools.Compare(xls, doc, new RangeSelection("table1", "A1")), "invalid_input", "compare of HTML with one range", "left and right are required");
        Refused(await tools.Compare(xls, doc, mode: "raw"), "invalid_input", "compare mode without ranges on HTML", "mode", "HTML document (.xls)");

        // Write, native and render tools keep refusing HTML, pointing at the read tools.
        string webPage = Path.Combine(files, "page.html");
        File.Copy(simple, webPage);
        Refused(await tools.EditWorkbook(xls, Path.Combine(files, "edit.xlsx"), revision, new([new("Sheet1", [new("A1", text: "x")])])), "unsupported_format", "edit_workbook refuses HTML saved as .xls", "HTML saved as .xls is read as a document");
        Refused(await tools.CreateWorkingCopy(doc, Path.Combine(files, "copy.doc"), revision), "unsupported_format", "create_working_copy refuses HTML saved as .doc", "HTML saved as .doc");
        Refused(await tools.ReplaceWordText(doc, Path.Combine(files, "replaced.doc"), revision, "Apple", "Pear"), "unsupported_format", "replace_word_text refuses HTML saved as .doc");
        Refused(await tools.ReadNativeRange(xls, "Sheet1", "A1:A1"), "unsupported_format", "read_native_range refuses HTML saved as .xls");
        Refused(await tools.RenderPages(webPage, [1]), "unsupported_format", "render_pages refuses .html", "Reading .htm and .html files is supported");
        Refused(await tools.ExportPdf(simple, Path.Combine(files, "simple.pdf")), "unsupported_format", "export_pdf refuses .htm");

        Check(File.ReadAllBytes(xls).SequenceEqual(original) && Revision(xls) == revision, "reading leaves the HTML source byte-identical");
        Check(HtmlConversion.Runs == runs + 3, $"each revision converts once (export.xls, export.doc, simple.htm); refused tools never convert page.html ({HtmlConversion.Runs - runs})");
    }

    static string?[] Row(JsonElement item) => item.GetProperty("values").EnumerateArray().Select(v => v.ValueKind == JsonValueKind.Null ? null : v.GetString()).ToArray();

    // The tables of an HTML file read as worksheets by the workbook tools.
    static async Task Sheets(Tools tools, string files)
    {
        string xls = Path.Combine(files, "export.xls");
        long runs = HtmlConversion.Runs;
        var outline = Data(await tools.Inspect(xls));
        Check(outline.GetProperty("source").GetProperty("tables").GetRawText() == "[{\"sheet\":\"table1\",\"area\":\"A1:C5\"}]" && HtmlConversion.Runs == runs, "inspect lists the tables that can be read as sheets, from the cached document snapshot");
        var read = Data(await tools.Read(xls, ranges: [new(null, "A1:C5")]));
        var rows = read.GetProperty("result").GetProperty("items").EnumerateArray().Select(Row).ToArray();
        Check(rows.Select(r => string.Join("|", r)).SequenceEqual(["Name|Value|Note", "Span two||Tall", "A|B|", "Ragged only||", "Outer\nInner one | Inner two|x|y"]) && rows[1][1] is null && rows[2][2] is null,
            "ranges read a table as a sheet: a merged area holds its text once, a nested table is text of its cell: " + string.Join(" / ", rows.Select(r => string.Join("|", r))));
        Check(Format(read) == "html" && read.GetProperty("source").GetProperty("revision").GetString() == Revision(xls)
            && read.GetProperty("result").GetProperty("metadata").GetProperty("selections")[0].GetProperty("locatorPrefix").GetString() == "table1#", "a sheet read reports the original revision, contentFormat html and table1# locators");
        await tools.Read(xls, sheet: "table1", ranges: [new(null, "A2")]);
        await tools.Read(xls);
        Check(HtmlConversion.Runs == runs + 1, "the sheet snapshot is converted once and cached next to the document snapshot");
        var structures = Items(await tools.Inspect(xls, detail: "structures")).EnumerateArray().ToArray();
        Check(structures.Where(i => i.TryGetProperty("structure", out var s) && s.GetString() == "mergedArea").Select(i => i.GetProperty("ref").GetString()).SequenceEqual(["A2:B2", "C2:C3"])
            && structures.Any(i => i.TryGetProperty("storedCellArea", out var area) && area.GetString() == "A1:C5"), "detail=structures lists the sheets and the merged areas of colspan and rowspan");

        // Symbols that reports use by name, decoded alike in both views.
        string symbols = Path.Combine(files, "symbols.xls");
        await File.WriteAllTextAsync(symbols, "<table><tr><td>&Delta; &radic; &sum; &alpha;&omega; &hArr; &lang;x&rang; &spades;</td><td>&zznone;</td></tr></table>");
        const string decoded = "\u0394 \u221A \u2211 \u03B1\u03C9 \u21D4 \u27E8x\u27E9 \u2660";
        Check(Row(Items(await tools.Read(symbols, ranges: [new(null, "A1:B1")]))[0]).SequenceEqual([decoded, "&zznone;"])
            && Items(await tools.Search(symbols, decoded, match: "contains")).GetArrayLength() > 0, "Greek letters and mathematical symbols decode by their HTML 4 names in both views");

        // A web application's export: a layout wrapper, a title table, a long data table with a
        // nested table and codes that look like numbers, an empty table and a second small table.
        string export = Path.Combine(files, "tracking.xls");
        var html = new StringBuilder("<html><body>Outside text<table><tr><td><h1>Wrapper title</h1><table border=1><caption>Caption text</caption><thead><tr><th>No<th>Code<th>Status<th>Detail</thead><tbody>");
        for (int i = 1; i <= 130; i++)
            html.Append(System.Globalization.CultureInfo.InvariantCulture, $"<tr><td>{i}<td>{i:00000}</td><td>{(i % 2 == 0 ? "Open" : "Done")}</td><td>{(i == 77 ? "<p>First</p><p>Second<br>line</p><table><tr><td>n1<td>n2<tr><td>n3<td>1.234,50</table>" : i == 78 ? "&nbsp;" : "row &amp; " + i)}</td></tr>");
        html.Append("</tbody></table></td></tr></table><table></table><table><tr><td rowspan=9>Key</td><td colspan=2>Wide</td></tr><tr><td>00042</td><td>last</td></tr></table></body></html>");
        await File.WriteAllTextAsync(export, html.ToString());
        Check(Data(await tools.Inspect(export)).GetProperty("source").GetProperty("tables").GetRawText() == "[{\"sheet\":\"table1\",\"area\":\"A1:D131\"},{\"sheet\":\"table2\",\"area\":\"A1:C2\"}]",
            "a one-cell layout table and an empty table are not sheets; a long table is one sheet");
        var found = Items(await tools.FindRows(export, ["table1"], "Code", "00077", ["No", "Status", "Detail"])).EnumerateArray().ToArray();
        Check(found.Length == 2 && found[0].GetProperty("status").GetString() == "unique_key" && found[1].GetProperty("row").GetInt32() == 78
            && found[1].GetProperty("values").GetProperty("Detail").GetString() == "First\nSecond\nline\nn1 | n2\nn3 | 1.234,50" && found[1].GetProperty("values").GetProperty("No").GetString() == "77",
            "find_rows finds a row by key in an HTML table; values stay text as shown: " + string.Join(" ", found.Select(f => f.GetRawText())));
        Check(Items(await tools.FindRows(export, ["table1"], "Status", "Open", ["Code"], filters: [new ColumnFilter("No", "78")])).EnumerateArray().Count(i => i.TryGetProperty("values", out _)) == 1, "find_rows filters apply to an HTML table");
        var blank = Items(await tools.Read(export, ranges: [new("table1", "D79:D79")]));
        Check(blank[0].GetProperty("values")[0].ValueKind == JsonValueKind.Null, "a cell with only &nbsp; is blank");
        var hits = Items(await tools.Search(export, "00042", sheets: ["table1", "table2"], headerRow: 1)).EnumerateArray().ToArray();
        var second = hits.Single(i => i.TryGetProperty("summary", out _) && i.GetProperty("sheet").GetString() == "table2");
        Check(hits.Count(i => i.TryGetProperty("locator", out _)) == 2 && hits.Any(i => i.TryGetProperty("locator", out var l) && l.GetString() == "table1#B43") && hits.Any(i => i.TryGetProperty("locator", out var l) && l.GetString() == "table2#B2")
            && second.GetProperty("replaceableCount").GetInt32() == 0, "search with sheets returns cell locators of HTML tables, none replaceable");
        Check(!Items(await tools.Search(export, "Outside text", sheets: ["table1"])).EnumerateArray().Any(i => i.TryGetProperty("locator", out _)) && Items(await tools.Search(export, "Outside text")).ToString().Contains("block/1", StringComparison.Ordinal),
            "text outside the tables is found in the document, not in the sheets");
        Check(Items(await tools.Inspect(export, detail: "structures")).EnumerateArray().Where(i => i.TryGetProperty("structure", out var s) && s.GetString() == "mergedArea").Select(i => i.GetProperty("ref").GetString()).SequenceEqual(["A1:A2", "B1:C1"]),
            "a rowspan past the end of its table is clipped to the last row");
        Refused(await tools.Read(export, ranges: [new("Sheet1", "A1")]), "sheet_not_found", "a guessed sheet name lists the tables", "\"table1\", \"table2\"");
        Refused(await tools.Read(export, ranges: [new(null, "A1")]), "invalid_input", "a range without a sheet in a file with several tables", "sheet is required");

        // Pages of one query survive the expiry of the snapshot: the conversion is deterministic.
        var paged = new List<string>();
        string? next = null;
        do
        {
            var page = Data(await tools.Read(export, ranges: [new("table1", "A1:D131")], pageSize: 40, continuation: next)).GetProperty("result");
            paged.AddRange(page.GetProperty("items").EnumerateArray().Select(i => i.GetRawText()));
            next = page.GetProperty("pagination").Next();
            tools.Conversions.ExpireAll();
        }
        while (next is not null);
        Check(paged.Count == 131 && paged.Distinct().Count() == 131, "a sheet read pages through the whole table, also after its snapshot expired");

        // compare: an HTML table with a workbook of the same values, and with a changed export.
        string workbook = Path.Combine(files, "tracking.xlsx");
        Data(await tools.CreateWorkbook(workbook, new([new("Data", [new("A1", text: "Key"), new("B1", text: "Wide"), new("B2", text: "00042"), new("C2", text: "changed")])])));
        var differences = Items(await tools.Compare(export, workbook, new("table2", "A1:C2"), new("Data", "A1:C2")));
        Check(differences.GetArrayLength() == 1 && differences[0].GetProperty("left").GetProperty("locator").GetString() == "table2#C2", "compare with ranges compares an HTML table with a workbook: " + differences);
        string docx = Path.Combine(files, "simple-sheets.docx");
        Data(await tools.CreateWord(docx, new([new("paragraph", "x")])));
        Refused(await tools.Compare(export, docx, new("table2", "A1"), new("table1", "A1")), "invalid_input", "an HTML table and a Word document are not compared by ranges", "same type");
        string old = Revision(export);
        await File.WriteAllTextAsync(export, html.ToString().Replace("last", "newer", StringComparison.Ordinal));
        Check(Items(await tools.Read(export, ranges: [new("table2", "C2")]))[0].GetProperty("values")[0].GetString() == "newer", "a changed export is converted again");
        Refused(await tools.Read(export, ranges: [new("table2", "C2")], expectedRevision: old), "stale_revision", "the old revision of a changed export is refused");

        string plain = Path.Combine(files, "plain.htm");
        await File.WriteAllTextAsync(plain, "<p>No tables here</p><table><tr><td>layout</td></tr></table>");
        Check(!Data(await tools.Inspect(plain)).GetProperty("source").TryGetProperty("tables", out _), "inspect lists no tables for a page without data tables");
        Refused(await tools.Read(plain, ranges: [new(null, "A1")]), "sheet_not_found", "a page without data tables has no sheets", "no data table", "startBlock");

        long characters = HtmlSheets.MaxCharacters;
        try
        {
            HtmlSheets.MaxCharacters = 2000;
            tools.Conversions.ExpireAll();
            Refused(await tools.Read(export, ranges: [new("table1", "A1")]), "unsupported_structure", "the worksheet size bound is refused cleanly", "more than 2000 characters");
        }
        finally { HtmlSheets.MaxCharacters = characters; }
        string many = Path.Combine(files, "many-tables.htm");
        await File.WriteAllTextAsync(many, string.Concat(Enumerable.Range(1, HtmlSheets.MaxSheets + 1).Select(i => $"<table><tr><td>a{i}<td>b</table>")));
        var listed = Data(await tools.Inspect(many)).GetProperty("source");
        Check(listed.GetProperty("tables").GetArrayLength() == Tools.MaxListedTables && listed.GetProperty("tableCount").GetInt32() == HtmlSheets.MaxSheets + 1, "inspect lists the first tables and counts all");
        Refused(await tools.Read(many, ranges: [new("table1", "A1")]), "unsupported_structure", "more tables than sheets allowed are refused, never cut", "more than 1000 tables");
    }

    // Content decides the route for .xls, .xlsb, .doc, .htm and .html.
    static async Task Sniffing(Tools tools, string files)
    {
        const string body = "<h2>Sniffed</h2><p>Sniff body</p>";
        var cases = new (string Name, byte[] Bytes)[]
        {
            ("bom-doctype.xls", [0xEF, 0xBB, 0xBF, .. Encoding.UTF8.GetBytes("<!DOCTYPE html><html><body>" + body + "</body></html>")]),
            ("lower-doctype.doc", Encoding.UTF8.GetBytes("<!doctype html>\n<html><body>" + body)),
            ("vml.xls", Encoding.UTF8.GetBytes("<html xmlns:v='urn:schemas-microsoft-com:vml'\nxmlns:o='urn:schemas-microsoft-com:office:office'>\n<body>" + body + "</body></html>")),
            ("upper.xls", Encoding.UTF8.GetBytes("<HTML><BODY>" + body.ToUpperInvariant().Replace("SNIFFED", "Sniffed").Replace("SNIFF BODY", "Sniff body") + "</BODY></HTML>")),
            ("utf16le.xls", [.. Encoding.Unicode.GetPreamble(), .. Encoding.Unicode.GetBytes("<html><body>" + body + "</body></html>")]),
            ("utf16be.doc", [.. Encoding.BigEndianUnicode.GetPreamble(), .. Encoding.BigEndianUnicode.GetBytes("<html><body>" + body + "</body></html>")]),
            ("whitespace.xls", Encoding.UTF8.GetBytes("\r\n\r\n   \t<table><tr><td>Sniff body</td></tr></table><h2>Sniffed</h2>")),
            ("xhtml.xlsb", Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>\n<!DOCTYPE html PUBLIC \"-//W3C//DTD XHTML 1.0//EN\" \"x\">\n<html xmlns=\"http://www.w3.org/1999/xhtml\"><body>" + body + "</body></html>")),
            ("comment-first.doc", Encoding.UTF8.GetBytes("<!-- exported -->\n<head><meta charset=utf-8></head><body>" + body)),
            ("fragment.htm", Encoding.UTF8.GetBytes("<div><h2>Sniffed</h2>Sniff body</div>")),
            ("fragment.html", Encoding.UTF8.GetBytes("Sniff body <h2>Sniffed</h2>")),
        };
        foreach (var (name, bytes) in cases)
        {
            string path = Path.Combine(files, name);
            File.WriteAllBytes(path, bytes);
            var data = Data(await tools.Read(path));
            var texts = Texts(data.GetProperty("result").GetProperty("items"));
            Check(Format(data) == "html" && texts.Contains("Sniffed") && texts.Contains("Sniff body"), $"{name} is read as HTML: {string.Join("|", texts)}");
        }
        string meta = Path.Combine(files, "meta1252.xls");
        File.WriteAllBytes(meta, [.. Encoding.ASCII.GetBytes("<html><head><meta http-equiv=\"Content-Type\" content=\"text/html; charset=windows-1252\"></head><body><p>Caf"), 0xE9, .. Encoding.ASCII.GetBytes(" 1252 &#150;</p></body></html>")]);
        Check(Texts(Items(await tools.Read(meta))).Contains("Café 1252 –"), "a meta charset selects Windows-1252; &#150; maps to the dash as in browsers");
        string guessed = Path.Combine(files, "guessed.doc");
        File.WriteAllBytes(guessed, [.. Encoding.ASCII.GetBytes("<html><body><p>Na"), 0xEF, .. Encoding.ASCII.GetBytes("ve</p></body></html>")]);
        Check(Texts(Items(await tools.Read(guessed))).Contains("Naïve"), "invalid UTF-8 without a declaration falls back to Windows-1252");
        string utf8 = Path.Combine(files, "utf8.xls");
        File.WriteAllText(utf8, "<html><body><p>Ünïcödé ✓</p></body></html>", new UTF8Encoding(false));
        Check(Texts(Items(await tools.Read(utf8))).Contains("Ünïcödé ✓"), "valid UTF-8 without a declaration is UTF-8");

        // OpenXML packages under legacy names are read directly.
        string docx = Path.Combine(files, "source.docx"), xlsx = Path.Combine(files, "source.xlsx");
        Data(await tools.CreateWord(docx, new([new("heading", "Package"), new("paragraph", "Real docx body.")])));
        Data(await tools.CreateWorkbook(xlsx, new([new("Data", [new("A1", text: "Key"), new("B1", text: "Amount"), new("A2", text: "ITEM-1"), new("B2", number: 5)])])));
        string docAsDoc = Path.Combine(files, "package.doc");
        File.Copy(docx, docAsDoc);
        var docInspect = Data(await tools.Inspect(docAsDoc));
        Check(Format(docInspect) == "docx" && !docInspect.GetProperty("source").TryGetProperty("macros", out _) && Items(await tools.Read(docAsDoc)).ToString() == Items(await tools.Read(docx)).ToString(),
            "a .docx package named .doc is read directly: contentFormat docx, same blocks");
        Check(Items(await tools.Compare(docAsDoc, docx)).GetArrayLength() == 0 && Data(await tools.Search(docAsDoc, "Real docx")).GetProperty("result").GetProperty("items").GetArrayLength() > 0, "compare and search read the package named .doc");
        string docmAsDoc = Path.Combine(files, "macros.doc");
        File.Copy(docx, docmAsDoc);
        using (var zip = ZipFile.Open(docmAsDoc, ZipArchiveMode.Update))
        using (var stream = zip.CreateEntry("word/vbaProject.bin").Open()) stream.Write(LegacyVerification.Compound(("PROJECT", Encoding.ASCII.GetBytes("ID=\"{0}\""))));
        Check(Data(await tools.Inspect(docmAsDoc)).GetProperty("source").GetProperty("macros").GetString() == Tools.MacrosNote, "a macro-enabled package named .doc reports macros (never read or run)");
        RangeSelection[] range = [new("Data", "A1:B2")];
        foreach (string name in new[] { "package.xls", "package.xlsb" })
        {
            string path = Path.Combine(files, name);
            File.Copy(xlsx, path);
            var data = Data(await tools.Read(path, ranges: range));
            Check(Format(data) == "xlsx" && data.GetProperty("result").GetProperty("items").ToString() == Items(await tools.Read(xlsx, ranges: range)).ToString(), $"an .xlsx package named {Path.GetExtension(name)} is read directly: contentFormat xlsx");
            Check(Items(await tools.FindRows(path, ["Data"], "Key", "ITEM-1", ["Amount"])).EnumerateArray().Any(i => i.TryGetProperty("row", out var row) && row.GetInt32() == 2), $"find_rows reads the package named {Path.GetExtension(name)}");
        }
        string wordAsXls = Path.Combine(files, "word.xls");
        File.Copy(docx, wordAsXls);
        Refused(await tools.Inspect(wordAsXls), "unsupported_format", "a Word package named .xls points at renaming", "Rename it to .docx");
        string zipAsHtml = Path.Combine(files, "zip.html");
        File.Copy(docx, zipAsHtml);
        Refused(await tools.Read(zipAsHtml), "unsupported_format", "a ZIP package named .html is refused", "not HTML text");

        // Other content stays refused; binary Office still needs Office.
        string text = Path.Combine(files, "plain.xls");
        File.WriteAllText(text, "just some exported text\nsecond line\n");
        Refused(await tools.Inspect(text), "unsupported_format", "plain text saved as .xls is refused", "neither an Excel 97-2003 binary workbook nor HTML");
        string spreadsheet2003 = Path.Combine(files, "xmlss.xls");
        File.WriteAllText(spreadsheet2003, "<?xml version=\"1.0\"?>\n<?mso-application progid=\"Excel.Sheet\"?>\n<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"><Worksheet ss:Name=\"S\"><Table><Row><Cell><Data ss:Type=\"String\">x</Data></Cell></Row></Table></Worksheet></Workbook>");
        Refused(await tools.Inspect(spreadsheet2003), "unsupported_format", "XML Spreadsheet 2003 saved as .xls is refused", "XML Spreadsheet 2003");
        string rtf = Path.Combine(files, "notes.doc");
        File.WriteAllText(rtf, "{\\rtf1 plain text}");
        Refused(await tools.Read(rtf), "unsupported_format", "RTF saved as .doc is refused", "Word 97-2003");
        string binary = Path.Combine(files, "noise.doc");
        File.WriteAllBytes(binary, [1, 0, 2, 0, 3, 0, 255, 254, 0, 7]);
        Refused(await tools.Read(binary), "unsupported_format", "binary noise saved as .doc is refused", "neither");
        string cfb = Path.Combine(files, "binary.xls");
        File.WriteAllBytes(cfb, LegacyVerification.Compound(("Workbook", LegacyVerification.Biff(false))));
        long before = HtmlConversion.Runs;
        Refused(await tools.Inspect(cfb), "backend_unavailable", "a real compound .xls still goes to the Office conversion (disabled here)", "Excel Workbook (.xlsx)");
        Check(HtmlConversion.Runs == before, "a compound file never reaches the HTML conversion");
    }

    // Malformed markup never throws outside a bounded refusal or hangs; conversion is deterministic.
    static async Task Robustness(Tools tools, string files, string directory)
    {
        string[] malformed =
        [
            "<p>unterminated comment <!-- never closed",
            "<<<>>> < 5 and > 3 & && &#; &#x; &#99999999999; &; <!> <!-> <? pi > </ > </3>",
            "<table><td>no tr<td>two</table><table></table><table><caption>Cap</caption><tr></tr></table>",
            "<tr><td>no table</td></tr>text after",
            "<a href=x<b>bold?</b> <a href='unterminated>tail",
            "</p></div></li></table></tr></td>stray",
            "<p attr=\"unterminated>text",
            "<script>never closed <p>hidden",
            "<ul><li>a<ol><li>b</ul>c<li>orphan item",
            "<b><p>x</b>y</p><i><table><tr><td>z</i>w</table>",
            "\u0001\u0002 control \u000B chars \uFFFF and \uD800 lone surrogate",
            "<table><tr><td rowspan=0 colspan=-3>a<td rowspan=99999 colspan=99999>b</table>",
            "<pre>\n\n\ttabbed\r\n</pre><listing>x</listing><plaintext><p>raw to end",
            "<v:shape><v:shape>nested vml</v:shape></v:shape>after<v:imagedata src=x />tail",
            "<table><tr><td>a</td>text between<td>b</td></tr>more<tr><td>c</td></tr></table>",
            "<img src=\"data:image/png;base64,!!!!\"><img src=\"data:,plain\"><img src=\"data:image/svg+xml;base64,PHN2Zz4=\"><img src=\"cid:part1\"><img src=\"file:///C:/x.png\"><img src=\"\\\\server\\share\\x.png\">",
        ];
        for (int i = 0; i < malformed.Length; i++)
        {
            string path = Path.Combine(files, $"malformed-{i}.htm");
            await File.WriteAllTextAsync(path, malformed[i], new UTF8Encoding(false));
            var clock = Stopwatch.StartNew();
            var result = await tools.Read(path);
            Check(result.IsError != true && clock.ElapsedMilliseconds < 10_000, $"malformed markup {i} reads without error: {Problem(result)}");
        }
        var fostered = Items(await tools.Read(Path.Combine(files, "malformed-14.htm")));
        Check(fostered.EnumerateArray().Select(b => b.GetProperty("type").GetString()).SequenceEqual(["table", "paragraph", "paragraph", "table"]) && Texts(fostered).SequenceEqual(["a", "b", "text between", "more", "c", ""]),
            "text between table cells is kept as paragraphs after the row it interrupts; the table continues after it");
        var images = Objects(Items(await tools.Read(Path.Combine(files, "malformed-15.htm"))), "reason").Select(i => i.TryGetProperty("target", out var t) ? t.GetString()! : "").ToArray();
        Check(images.Length == 6 && images[0].Contains("invalid base64", StringComparison.Ordinal) && images[1].Contains("not base64", StringComparison.Ordinal) && images[2].Contains("not a PNG, JPEG, GIF or BMP", StringComparison.Ordinal)
            && images[3] == "cid:part1" && images[4] == "file:///C:/x.png", "unsupported data URIs and other sources are reported with a reason, not embedded: " + string.Join(" | ", images));

        // Random tag soup: every conversion reads completely through the Word readers.
        var random = new Random(20261218);
        string[] tags = ["p", "div", "span", "b", "i", "u", "table", "tr", "td", "th", "ul", "ol", "li", "h1", "h3", "br", "pre", "a", "img", "hr", "tbody", "caption", "dl", "dt", "dd", "font", "o:p", "v:shape", "sup", "script", "style", "xml"];
        var soup = Stopwatch.StartNew();
        string scratch = Path.Combine(directory, "soup");
        Directory.CreateDirectory(scratch);
        int converted = 0, sheetsRead = 0;
        for (int doc = 0; doc < 60; doc++)
        {
            var text = new StringBuilder();
            for (int t = 0; t < 1500; t++)
            {
                string tag = tags[random.Next(tags.Length)];
                switch (random.Next(6))
                {
                    case 0: text.Append("</").Append(tag).Append('>'); break;
                    case 1: text.Append(" word").Append(random.Next(1000)).Append(random.Next(4) == 0 ? "&nbsp;" : " "); break;
                    case 2: text.Append('<').Append(tag).Append(random.Next(3) == 0 ? " colspan=" + random.Next(-2, 5) + " rowspan=\"" + random.Next(-1, 4) + "\"" : "").Append(random.Next(5) == 0 ? "/>" : ">"); break;
                    case 3: text.Append(random.Next(3) switch { 0 => "<!-- c -->", 1 => "&amp;&#x2603;", _ => "<![if x]>r<![endif]>" }); break;
                    default: text.Append('<').Append(tag).Append('>').Append("t").Append(random.Next(100)); break;
                }
            }
            string output = Path.Combine(scratch, $"soup-{doc}.docx");
            using var source = new MemoryStream(Encoding.UTF8.GetBytes(text.ToString()));
            try
            {
                var tables = HtmlConversion.Convert(source, output, CancellationToken.None).Sheets;
                // Both snapshots number and measure the tables alike, and every sheet reads.
                if (tables.Count > 0)
                {
                    Directory.CreateDirectory(Path.Combine(scratch, "sheets-" + doc));
                    string package = Path.Combine(scratch, "sheets-" + doc, HtmlSheets.FileName);
                    var sheets = HtmlConversion.ConvertSheets(source, package, CancellationToken.None);
                    using var workbook = new WorkbookReader(package);
                    if (!sheets.Select(s => (s.Name, s.Area)).SequenceEqual(tables.Select(s => (s.Name, s.Area))) || !workbook.Sheets.Select(s => s.Name).SequenceEqual(tables.Select(s => s.Name)))
                        throw new InvalidOperationException("FAIL: the document and the sheets of soup document " + doc + " disagree about its tables");
                    foreach (var sheet in sheets)
                        foreach (var (row, cells) in workbook.Rows(sheet.Name))
                            if (row > sheet.Rows || cells.Any(c => ReadingPackage.Address(c.Address).Col > sheet.Columns))
                                throw new InvalidOperationException("FAIL: a cell lies outside the area of " + sheet.Name + " in soup document " + doc);
                    _ = workbook.InspectDetail("structures", 1000, CancellationToken.None).Count();
                    sheetsRead += sheets.Count;
                }
                using var word = new WordReader(output);
                int blocks = 0;
                for (int start = 1; ; start += 1000)
                {
                    int n = word.Blocks(start, 1000, CancellationToken.None).Count();
                    blocks += n;
                    if (n < 1000) break;
                }
                _ = word.HeadingOutline(9, CancellationToken.None).Count();
                _ = word.FindText("word1", true, 20, 50, false, CancellationToken.None).Count();
                _ = word.Markdown(new MarkdownSummary(), CancellationToken.None);
                converted++;
            }
            catch (FoliraException e) when (e.Code == "unsupported_structure" && e.Message.Contains("nests elements", StringComparison.Ordinal)) { converted++; }
        }
        Check(converted == 60 && soup.ElapsedMilliseconds < 120_000, $"60 random tag-soup documents convert and read through every Word reader ({soup.ElapsedMilliseconds} ms)");
        Check(sheetsRead > 0, $"the tables of the tag-soup documents read as sheets with the same names and areas ({sheetsRead} sheets)");
        RandomGrids(scratch);
        string first = Path.Combine(scratch, "same-1.docx"), second = Path.Combine(scratch, "same-2.docx");
        byte[] sample = File.ReadAllBytes(Path.Combine(files, "export.xls"));
        using (var a = new MemoryStream(sample)) HtmlConversion.Convert(a, first, CancellationToken.None);
        using (var b = new MemoryStream(sample)) HtmlConversion.Convert(b, second, CancellationToken.None);
        static byte[] Part(string path, string name) { using var zip = ZipFile.OpenRead(path); using var s = zip.GetEntry(name)!.Open(); using var m = new MemoryStream(); s.CopyTo(m); return m.ToArray(); }
        Check(Part(first, "word/document.xml").SequenceEqual(Part(second, "word/document.xml")) && Part(first, "word/_rels/document.xml.rels").SequenceEqual(Part(second, "word/_rels/document.xml.rels")),
            "conversion is deterministic: the same bytes give the same document and relationships");
    }

    static async Task Bounds(Tools tools, string files)
    {
        string bomb = Path.Combine(files, "depth.htm");
        await File.WriteAllTextAsync(bomb, string.Concat(Enumerable.Repeat("<div>", 100_000)) + "deep");
        int entries = Entries(tools);
        Refused(await tools.Read(bomb), "unsupported_structure", "a depth bomb is refused cleanly", "256 levels");
        Check(Entries(tools) == entries, "a failed conversion is not cached");
        var deep = new StringBuilder();
        for (int level = 1; level <= 10; level++) deep.Append("<table><tr><td>L").Append(level).Append("</td><td>");
        deep.Append("<table><tr><td>deep</td><td>cell</td></tr></table>");
        for (int level = 1; level <= 10; level++) deep.Append("</td></tr></table>");
        string nested = Path.Combine(files, "nested.htm");
        await File.WriteAllTextAsync(nested, deep.ToString());
        var nestedBlocks = Items(await tools.Read(nested));
        var flattened = Texts(nestedBlocks);
        Check(flattened.SequenceEqual(["L1", "L2", "L3", "L4", "L5", "L6", "L7", "L8", "L9", "L10", "deep | cell"]), "tables nested deeper than 8 levels are flattened into 'a | b' text inside the eighth: " + string.Join(", ", flattened));
        var big = new StringBuilder("<table>");
        for (int r = 1; r <= 120; r++) big.Append("<tr><td>R").Append(r).Append(r == 49 ? "</td><td rowspan=4>Across</td></tr>" : r is >= 50 and <= 52 ? "</td></tr>" : "</td><td>x</td></tr>");
        string chunked = Path.Combine(files, "chunked.htm");
        await File.WriteAllTextAsync(chunked, big.Append("</table>").ToString());
        var chunks = Items(await tools.Read(chunked, maxPageBytes: 220_000));
        Check(chunks.GetArrayLength() == 3 && chunks.EnumerateArray().All(b => b.GetProperty("type").GetString() == "table") && chunks[0].GetProperty("rows").GetArrayLength() == 50
            && chunks[1].GetProperty("rows")[0][1].GetProperty("verticalMerge").GetString() == "continue",
            "a long HTML table is read in table blocks of 50 rows; a rowspan across the split continues in the next block");
        // Small pages split the HTML-derived table blocks between rows; firstRow keeps derived locators exact.
        var leanParts = new List<JsonElement>();
        for (string? cursor = null; ;)
        {
            var page = Data(await tools.Read(chunked, maxPageBytes: 1024, continuation: cursor)).GetProperty("result");
            Check(System.Text.Encoding.UTF8.GetByteCount(page.GetProperty("items").GetRawText()) <= 1024, "an HTML table page stays within maxPageBytes 1024");
            leanParts.AddRange(page.GetProperty("items").EnumerateArray().Select(i => i.Clone()));
            if ((cursor = page.GetProperty("pagination").TryGetProperty("next", out var n) ? n.GetString() : null) is null) break;
        }
        var derived = leanParts.SelectMany(p => p.GetProperty("rows").EnumerateArray().SelectMany((row, r) => row.EnumerateArray().Select((_, c) =>
            $"{p.GetProperty("locator").GetString()}/row/{(p.TryGetProperty("firstRow", out var f) ? f.GetInt32() : 1) + r}/cell/{c + 1}"))).ToArray();
        var detailedCells = Items(await tools.Read(chunked, maxPageBytes: 220_000, format: "detailed")).EnumerateArray()
            .SelectMany(b => b.GetProperty("rows").EnumerateArray().SelectMany(r => r.GetProperty("cells").EnumerateArray().Select(c => c.GetProperty("locator").GetString()))).ToArray();
        Check(leanParts.Count > 3 && leanParts.Any(p => p.TryGetProperty("firstRow", out _)) && derived.SequenceEqual(detailedCells)
            && leanParts.SelectMany(p => p.GetProperty("rows").EnumerateArray()).Select(r => r.GetRawText()).SequenceEqual(chunks.EnumerateArray().SelectMany(b => b.GetProperty("rows").EnumerateArray()).Select(r => r.GetRawText())),
            $"HTML-derived table blocks page by rows ({leanParts.Count} parts); every row once, and derived locators equal the detailed ones");
        string longText = Path.Combine(files, "long.htm");
        await File.WriteAllTextAsync(longText, "<p>" + string.Concat(Enumerable.Repeat("word ", 14_000)) + "</p><p>" + string.Concat(Enumerable.Range(0, 40).Select(i => "<img src=\"https://example.invalid/" + i + ".png\">")) + "</p>");
        var longBlocks = Items(await tools.Read(longText, maxPageBytes: 220_000));
        Check(longBlocks.GetArrayLength() == 5 && longBlocks[0].GetProperty("text").GetString()!.Length <= 32_000 && longBlocks[2].GetProperty("text").GetString()!.Length < 32_000
            && longBlocks[3].GetProperty("images").GetArrayLength() == 32 && longBlocks[4].GetProperty("images").GetArrayLength() == 8,
            "a paragraph above 32,000 characters continues in the next one; more than 32 images per paragraph continue too");

        long tags = HtmlConversion.MaxTags, imageBytes = HtmlConversion.MaxImageBytes, documentBytes = HtmlConversion.MaxDocumentBytes;
        try
        {
            HtmlConversion.MaxTags = 1000;
            string many = Path.Combine(files, "tags.htm");
            await File.WriteAllTextAsync(many, string.Concat(Enumerable.Repeat("<span>x</span>", 1500)));
            Refused(await tools.Read(many), "unsupported_structure", "the element cap is refused cleanly", "more than 1000 tags");
            HtmlConversion.MaxTags = tags;
            HtmlConversion.MaxImageBytes = 50;
            string image = Path.Combine(files, "image-cap.htm");
            await File.WriteAllTextAsync(image, "<p><img src=\"data:image/png;base64," + Convert.ToBase64String(Png(files)) + "\"></p>");
            Refused(await tools.Read(image), "unsupported_structure", "the total image bytes cap is refused cleanly", "bytes of images");
            HtmlConversion.MaxImageBytes = imageBytes;
            HtmlConversion.MaxDocumentBytes = 4000;
            string text = Path.Combine(files, "document-cap.htm");
            await File.WriteAllTextAsync(text, string.Concat(Enumerable.Range(0, 200).Select(i => "<p>paragraph " + i + "</p>")));
            Refused(await tools.Read(text), "unsupported_structure", "the snapshot document part limit is refused cleanly", "document XML");
        }
        finally
        {
            HtmlConversion.MaxTags = tags;
            HtmlConversion.MaxImageBytes = imageBytes;
            HtmlConversion.MaxDocumentBytes = documentBytes;
        }
        Check(Entries(tools) <= LegacyConversions.MaxEntries, "the snapshot cache stays within its entry bound");
    }

    // Random tables with colspans, rowspans, ragged rows, omitted end tags, nested tables and layout
    // wrappers: every cell and merged area is where a separate walk of the HTML grid puts it.
    static void RandomGrids(string scratch)
    {
        var random = new Random(20261222);
        int tables = 0, cellsSeen = 0, areasSeen = 0;
        for (int doc = 0; doc < 80; doc++)
        {
            var html = new StringBuilder("<html><body>");
            var expected = new List<(Dictionary<string, string> Cells, HashSet<string> Merged)>();
            for (int t = random.Next(1, 5); t > 0; t--)
            {
                bool wrapped = random.Next(4) == 0, closed = random.Next(2) == 0;
                int rows = random.Next(2, 70), width = random.Next(2, 9);
                var cells = new Dictionary<string, string>();
                var spans = new List<(int Row, int Column, int Rows, int Columns)>();
                var taken = new HashSet<(int Row, int Column)>();
                html.Append("<p>between</p>").Append(wrapped ? "<table><tr><td>" : "").Append("<table>");
                for (int r = 1; r <= rows; r++)
                {
                    html.Append("<tr>");
                    // The first row is full, so the table is never a layout wrapper.
                    for (int c = 1; c <= width; c++)
                    {
                        if (taken.Contains((r, c))) continue;
                        if (r > 1 && c > 1 && random.Next(12) == 0) break;
                        int columns = r > 1 && random.Next(6) == 0 ? random.Next(2, 4) : 1, down = random.Next(8) == 0 ? random.Next(2, 6) : 1;
                        while (columns > 1 && Enumerable.Range(c, columns).Any(x => x > width || taken.Contains((r, x)))) columns--;
                        for (int y = r; y < r + down; y++)
                            for (int x = c; x < c + columns; x++) taken.Add((y, x));
                        string value = random.Next(9) == 0 ? "" : $"v{r}.{c}";
                        string inner = value.Length > 0 && random.Next(25) == 0 ? "<table><tr><td>in</td><td rowspan=2>ner</td></tr><tr><td>x</td></tr></table>" : "";
                        html.Append(r == 1 ? "<th" : "<td").Append(columns > 1 ? $" colspan={columns}" : "").Append(down > 1 ? $" rowspan='{down}'" : "").Append('>').Append(value).Append(inner).Append(closed ? r == 1 ? "</th>" : "</td>" : "");
                        string address = ReadingPackage.Column(c) + r;
                        if (value.Length > 0) cells[address] = value + (inner.Length > 0 ? "\nin | ner\nx" : "");
                        if (columns > 1 || down > 1) spans.Add((r, c, down, columns));
                        c += columns - 1;
                    }
                    html.Append(closed ? "</tr>\n" : "\n");
                }
                html.Append("</table>").Append(wrapped ? "</td></tr></table>" : "");
                var merged = spans.Select(s => (s, Last: Math.Min(rows, s.Row + s.Rows - 1))).Where(s => s.Last > s.s.Row || s.s.Columns > 1)
                    .Select(s => $"{ReadingPackage.Column(s.s.Column)}{s.s.Row}:{ReadingPackage.Column(s.s.Column + s.s.Columns - 1)}{s.Last}").ToHashSet();
                expected.Add((cells, merged));
            }
            Directory.CreateDirectory(Path.Combine(scratch, "grid-" + doc));
            string package = Path.Combine(scratch, "grid-" + doc, HtmlSheets.FileName);
            using var source = new MemoryStream(Encoding.UTF8.GetBytes(html.Append("</body></html>").ToString()));
            HtmlConversion.ConvertSheets(source, package, CancellationToken.None);
            using var workbook = new WorkbookReader(package);
            if (workbook.Sheets.Count != expected.Count) throw new InvalidOperationException($"FAIL: grid document {doc} has {workbook.Sheets.Count} sheets, not {expected.Count}");
            var areas = JsonSerializer.SerializeToElement(workbook.InspectDetail("structures", 1000, CancellationToken.None).ToArray()).EnumerateArray().Where(i => i.TryGetProperty("structure", out var s) && s.GetString() == "mergedArea").ToLookup(i => i.GetProperty("sheet").GetString(), i => i.GetProperty("ref").GetString()!);
            for (int i = 0; i < expected.Count; i++)
            {
                string sheet = "table" + (i + 1);
                var actual = workbook.Rows(sheet).SelectMany(r => r.Cells).ToDictionary(c => c.Address, c => c.Value!);
                if (actual.Count != expected[i].Cells.Count || expected[i].Cells.Any(c => actual.GetValueOrDefault(c.Key) != c.Value))
                    throw new InvalidOperationException($"FAIL: cells of {sheet} in grid document {doc}: " + string.Join(", ", expected[i].Cells.Where(c => actual.GetValueOrDefault(c.Key) != c.Value).Take(3)) + " of " + actual.Count);
                if (!expected[i].Merged.SetEquals(areas[sheet]))
                    throw new InvalidOperationException($"FAIL: merged areas of {sheet} in grid document {doc}: " + string.Join(", ", expected[i].Merged.Except(areas[sheet]).Take(3)) + " / " + string.Join(", ", areas[sheet].Except(expected[i].Merged).Take(3)));
                tables++;
                cellsSeen += actual.Count;
                areasSeen += expected[i].Merged.Count;
            }
        }
        Check(tables > 100 && areasSeen > 1000, $"random HTML tables read as sheets with every cell and merged area in place ({tables} tables, {cellsSeen} cells, {areasSeen} merged areas)");
    }

    static int Entries(Tools tools) => JsonSerializer.SerializeToElement(tools.Conversions.State).GetProperty("entries").GetInt32();

    // A synthetic export with the shape of a 37 MB web-application ".xls": about 1,000 tables
    // (some nested), 96k paragraphs, 90k cells, 120k line breaks, 190k spans, 38k list items,
    // 1,400 remote images, read through a real server.
    static async Task Large(string directory)
    {
        string root = Path.Combine(directory, "large");
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "export.xls");
        var random = new Random(37);
        using (var writer = new StreamWriter(path, false, new UTF8Encoding(false), 1 << 20))
        {
            writer.Write("<html xmlns:v='urn:schemas-microsoft-com:vml' xmlns:o='urn:schemas-microsoft-com:office:office'>\n<head><meta http-equiv=Content-Type content='text/html; charset=utf-8'>\n<style>td { border: solid 1px } .MsoNormal { margin: 0 }</style>\n<!--[if gte mso 9]><xml><w:WordDocument></w:WordDocument></xml><![endif]-->\n</head>\n<body>\n");
            for (int s = 0; s < 1000; s++)
            {
                writer.Write($"<h3>Section {s}</h3>\n");
                for (int p = 0; p < 96; p++)
                {
                    string marker = s == 0 && p == 0 ? "FIRST-MARKER " : s == 999 && p == 95 ? "LAST-MARKER " : "";
                    writer.Write($"<p class=MsoNormal style='margin-bottom:0cm;line-height:normal;font-family:\"Arial\",sans-serif'><span style='font-size:10.0pt'>{marker}Record {s}.{p} lorem ipsum dolor sit amet&nbsp;value {random.Next(100000)}</span>");
                    if (p % 4 != 0) writer.Write("<br>");
                    writer.Write($"<span style='font-size:10.0pt'><b>{(p % 3 == 0 ? "<em>" : "")}detail{(p % 3 == 0 ? "</em>" : "")}</b> <u>{p}</u></span>{(p % 5 == 0 ? "<br><br>" : "")}</p>\n");
                }
                for (int l = 0; l < 18; l++)
                {
                    string list = l < 10 ? "ol" : "ul";
                    writer.Write($"<{list}>");
                    for (int i = 0; i < 2; i++) writer.Write($"<li><strong>Item {s}.{l}.{i}</strong> <i>note</i>&nbsp;text");
                    writer.Write(l % 9 == 0 ? $"<li>Nested<ul><li>deep {s}.{l}</ul>" : "");
                    writer.Write($"</{list}>\n");
                }
                for (int h = 0; h < 8; h++) writer.Write("<hr size=2 width='100%' align=center>\n");
                writer.Write($"<p><img width=120 height=40 src='https://cdn.example.invalid/images/{s}/photo.png' alt='photo {s}'>{(s % 5 < 2 ? $"<img src='https://cdn.example.invalid/images/{s}/logo.gif'>" : "")}</p>\n");
                if (s % 3 == 0) writer.Write($"<p><a href='https://example.invalid/records/{s}'>record link {s}</a></p>\n");
                writer.Write("<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0 style='border-collapse:collapse'>\n");
                if (s % 23 == 0) writer.Write("<thead><tr><th>Key</th><th>Value</th><th colspan=6>Details</th></tr></thead>\n");
                writer.Write("<tbody>\n");
                for (int r = 0; r < 12; r++)
                {
                    writer.Write("<tr>");
                    int cells = r % 2 == 0 ? 8 : 7;
                    for (int c = 0; c < cells; c++)
                    {
                        string token = s == 777 && r == 5 && c == 3 ? "MIDDLE-CELL-TOKEN " : "";
                        string span = r == 1 && c == 0 && s % 2 == 0 ? " colspan=2" : r == 2 && c == 1 && s % 4 != 3 ? " rowspan=2" : "";
                        if (r == 2 && c == 1 && s % 4 != 3) cells--;
                        string inner = r == 0 && c == 0 && s % 10 == 0 ? "<table border=1><tr><td>nested a</td><td>nested b</td></tr><tr><td>nested c</td><td>nested d</td></tr></table>" : "";
                        writer.Write($"<td valign=top style='width:60pt;border:solid windowtext 1.0pt;padding:0cm 5.4pt'{span}><span style='font-size:9.0pt'>{token}v{r}.{c}</span>{inner}</td>");
                    }
                    writer.Write("</tr>\n");
                }
                writer.Write("</tbody></table>\n");
            }
            writer.Write("</body></html>\n");
        }
        long size = new FileInfo(path).Length;
        Measure(FormattableString.Invariant($"large HTML export file {size} bytes"));
        Check(size is > 30_000_000 and < 45_000_000, "the large synthetic export is in the 37 MB range");

        // In process: the conversion alone.
        var clock = Stopwatch.StartNew();
        HtmlConversion.Result result;
        using (var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            result = HtmlConversion.Convert(source, Path.Combine(root, "converted.docx"), CancellationToken.None);
        Measure(FormattableString.Invariant($"large HTML in-process convert {clock.ElapsedMilliseconds} ms, snapshot document.xml {result.DocumentBytes} bytes, {result.BodyBlocks} top-level blocks, {result.Tables} table blocks, encoding {result.Encoding}"));
        Check(result.DocumentBytes < HtmlConversion.MaxDocumentBytes, "the large export's snapshot stays within the 32 MB XML part limit");

        // Through a real server, Office disabled.
        var info = Office.StartInfo("serve", "--root", root);
        var transport = new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira large HTML", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(20) });
        await using var client = await McpClient.CreateAsync(transport);
        async Task<CallToolResult> Call(string tool, params (string Key, object? Value)[] args)
            => await client.CallToolAsync(tool, args.ToDictionary(a => a.Key, a => a.Value), cancellationToken: new CancellationTokenSource(TimeSpan.FromMinutes(5)).Token);
        clock.Restart();
        var outline = Data(await Call("inspect", ("path", path)));
        long first = clock.ElapsedMilliseconds;
        var summary = outline.GetProperty("result").GetProperty("items")[0];
        int blocks = summary.GetProperty("bodyBlocks").GetInt32();
        Check(Format(outline) == "html" && summary.GetProperty("headingCount").GetInt32() == 1000, $"inspect converts and outlines the large export ({blocks} blocks, 1000 headings)");
        clock.Restart();
        var head = Data(await Call("read", ("path", path), ("count", 5)));
        long cached = clock.ElapsedMilliseconds;
        Check(Texts(head.GetProperty("result").GetProperty("items")).Any(t => t.StartsWith("FIRST-MARKER", StringComparison.Ordinal)), "read returns the first blocks");
        var tail = Data(await Call("read", ("path", path), ("startBlock", blocks - 3), ("count", 4)));
        Check(Texts(tail.GetProperty("result").GetProperty("items")).Any(t => t.Contains("v11.", StringComparison.Ordinal)) && blocks > 100_000, "read returns the last blocks");
        clock.Restart();
        string last = Data(await Call("search", ("path", path), ("query", "LAST-MARKER"))).GetProperty("result").GetProperty("items").GetRawText();
        long searched = clock.ElapsedMilliseconds;
        var hit = Data(await Call("search", ("path", path), ("query", "MIDDLE-CELL-TOKEN")));
        Check(hit.GetProperty("result").GetProperty("items").ToString().Contains("/row/6/cell/4", StringComparison.Ordinal) && last.Contains("\"match\":\"LAST-MARKER\"", StringComparison.Ordinal), "search finds the last paragraph and a cell token deep in the export with its cell locator");
        clock.Restart();
        var cell = Data(await Call("read", ("path", path), ("sheet", "table778"), ("ranges", new[] { new { range = "A6:H6" } })));
        long asSheet = clock.ElapsedMilliseconds;
        var everywhere = Data(await Call("search", ("path", path), ("query", "MIDDLE-CELL-TOKEN"), ("contextCells", 0))).GetProperty("result").GetProperty("items");
        Check(cell.GetProperty("result").GetProperty("items")[0].GetProperty("values")[3].GetString() == "MIDDLE-CELL-TOKEN v5.3" && summary.ValueKind == JsonValueKind.Object
            && outline.GetProperty("source").GetProperty("tableCount").GetInt32() == 1000, "one of 1,000 tables of the large export is read as a sheet");
        Measure(FormattableString.Invariant($"large HTML server first sheet read (conversion included) {asSheet} ms, search result items of all sheets {everywhere.GetArrayLength()}"));
        using var process = Process.GetProcessById(transport.ProcessId ?? throw new InvalidOperationException("server process unknown"));
        process.Refresh();
        Measure(FormattableString.Invariant($"large HTML server first inspect (conversion included) {first} ms, cached read {cached} ms, cached search {searched} ms, server peak working set {process.PeakWorkingSet64} bytes"));
    }
}
