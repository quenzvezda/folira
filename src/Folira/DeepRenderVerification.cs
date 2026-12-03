using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Protocol;

namespace Folira;

// deep-render-test <fresh-directory> [--office]. Synthetic fixtures only. The default run
// checks selection bounds without Office; --office renders deep, tall and wide selections
// through the owned native path and records timings.
public static class DeepRenderVerification
{
    [DllImport("user32.dll")] static extern uint GetClipboardSequenceNumber();

    // A deep render that took about 84 s before isolation must now finish well inside the
    // 90-second native bound; this threshold leaves room for a slow host.
    static readonly TimeSpan DeepBudget = TimeSpan.FromSeconds(30);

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
        string? actual = doc.RootElement.GetProperty("error").ValueKind == JsonValueKind.Object
            ? doc.RootElement.GetProperty("error").GetProperty("code").GetString() : null;
        Check(result.IsError == true && actual == code, label + " (" + actual + ")");
    }

    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    // Writes a one-sheet workbook. cell(row, column) returns inner XML for a cell or null.
    static void Workbook(string path, string sheet, int firstRow, int lastRow, int columns, Func<int, int, string?> cell, string? merge = null, string? trailing = null)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Put(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(text);
        }
        const string s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string p = "http://schemas.openxmlformats.org/package/2006/relationships";
        Put("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/></Types>");
        Put("_rels/.rels", $"<Relationships xmlns='{p}'><Relationship Id='rId1' Type='{r}/officeDocument' Target='xl/workbook.xml'/></Relationships>");
        Put("xl/workbook.xml", $"<workbook xmlns='{s}' xmlns:r='{r}'><sheets><sheet name='{sheet}' sheetId='1' r:id='rId1'/></sheets></workbook>");
        Put("xl/_rels/workbook.xml.rels", $"<Relationships xmlns='{p}'><Relationship Id='rId1' Type='{r}/worksheet' Target='worksheets/sheet1.xml'/></Relationships>");
        using var stream = zip.CreateEntry("xl/worksheets/sheet1.xml").Open();
        using var xml = new StreamWriter(stream, new UTF8Encoding(false));
        xml.Write($"<worksheet xmlns='{s}' xmlns:r='{r}'><sheetData>");
        for (int row = firstRow; row <= lastRow; row++)
        {
            xml.Write($"<row r='{row}'>");
            for (int column = 1; column <= columns; column++)
                if (cell(row, column) is string content)
                    xml.Write($"<c r='{ReadingPackage.Column(column)}{row}'{content}</c>");
            xml.Write("</row>");
        }
        xml.Write("</sheetData>");
        if (merge is not null) xml.Write($"<mergeCells count='1'><mergeCell ref='{merge}'/></mergeCells>");
        if (trailing is not null) xml.Write(trailing);
        xml.Write("</worksheet>");
    }

    // Adds column charts anchored at zero-based rows/columns. Each chart reads categories
    // and values from the given absolute references on the same sheet.
    static void AddCharts(string path, string sheet, params (int FromRow, int ToRow, int FromColumn, int ToColumn, string Categories, string Values)[] charts)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        void Put(string name, string text)
        {
            zip.GetEntry(name)?.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(text);
        }
        string ReadPart(string name)
        {
            using var reader = new StreamReader(zip.GetEntry(name)!.Open());
            return reader.ReadToEnd();
        }
        const string p = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        Put("xl/worksheets/_rels/sheet1.xml.rels", $"<Relationships xmlns='{p}'><Relationship Id='chartDrawing' Type='{r}/drawing' Target='../drawings/drawing1.xml'/></Relationships>");
        var anchors = new StringBuilder();
        var drawingRels = new StringBuilder($"<Relationships xmlns='{p}'>");
        var types = new StringBuilder("<Override PartName='/xl/drawings/drawing1.xml' ContentType='application/vnd.openxmlformats-officedocument.drawing+xml'/>");
        for (int i = 0; i < charts.Length; i++)
        {
            var c = charts[i];
            anchors.Append($"<xdr:twoCellAnchor><xdr:from><xdr:col>{c.FromColumn}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{c.FromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c.ToColumn}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{c.ToRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=''><xdr:nvGraphicFramePr><xdr:cNvPr id='{i + 2}' name='Synthetic chart {i + 1}'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x='0' y='0'/><a:ext cx='0' cy='0'/></xdr:xfrm><a:graphic><a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:chart xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' r:id='chart{i + 1}'/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>");
            drawingRels.Append($"<Relationship Id='chart{i + 1}' Type='{r}/chart' Target='../charts/chart{i + 1}.xml'/>");
            types.Append($"<Override PartName='/xl/charts/chart{i + 1}.xml' ContentType='application/vnd.openxmlformats-officedocument.drawingml.chart+xml'/>");
            Put($"xl/charts/chart{i + 1}.xml", $"<c:chartSpace xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:chart><c:autoTitleDeleted val='1'/><c:plotArea><c:layout/><c:barChart><c:barDir val='col'/><c:grouping val='clustered'/><c:ser><c:idx val='0'/><c:order val='0'/><c:cat><c:strRef><c:f>'{sheet}'!{c.Categories}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'{sheet}'!{c.Values}</c:f></c:numRef></c:val></c:ser><c:axId val='1'/><c:axId val='2'/></c:barChart><c:catAx><c:axId val='1'/><c:scaling><c:orientation val='minMax'/></c:scaling><c:axPos val='b'/><c:crossAx val='2'/><c:crosses val='autoZero'/></c:catAx><c:valAx><c:axId val='2'/><c:scaling><c:orientation val='minMax'/></c:scaling><c:axPos val='l'/><c:crossAx val='1'/><c:crosses val='autoZero'/></c:valAx></c:plotArea><c:plotVisOnly val='1'/></c:chart></c:chartSpace>");
        }
        Put("xl/drawings/drawing1.xml", $"<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:r='{r}'>{anchors}</xdr:wsDr>");
        Put("xl/drawings/_rels/drawing1.xml.rels", drawingRels + "</Relationships>");
        Put("[Content_Types].xml", ReadPart("[Content_Types].xml").Replace("</Types>", types + "</Types>"));
    }

    static string Number(double value) => $"><v>{value.ToString(System.Globalization.CultureInfo.InvariantCulture)}</v>";

    public static async Task RunAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        var policy = new FilePolicy([directory]);
        string small = Path.Combine(directory, "small.xlsx");
        Workbook(small, "Data", 1, 20, 4, (row, column) => Number(row * 10 + column));
        string? previousDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        try
        {
            if (!office) Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
            using var tools = new Tools(policy);
            Error(await tools.RenderRange(small, "Data", "A1:K1000"), "selection_limit", "more than 10000 cells refused");
            Error(await tools.RenderRange(small, "Data", "A1048570:A1048577"), "selection_limit", "rows past the sheet edge refused");
            Error(await tools.RenderRange(small, "Data", "XFD1:XFE2"), "selection_limit", "columns past XFD refused");
            Error(await tools.RenderRange(small, "Data", "B2:A1"), "selection_limit", "reversed rectangle refused");
            Error(await tools.RenderRange(small, "Data", "A1"), "invalid_input", "single address without rectangle refused");
            Error(await tools.ExportPdf(small, Path.Combine(directory, "refused.pdf"), "Data", "A1:CV101"), "selection_limit", "export applies the same cell bound");
            Error(await tools.RenderDocument(small, "A99990:D99999"), "selection_limit", "retained render_document prototype keeps its top-of-sheet limit");
            Check(!Office.Busy && !File.Exists(Path.Combine(directory, "refused.pdf")), "selection refusals precede Office activation and publication");
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previousDisabled); }
        if (!office)
        {
            Console.WriteLine("SKIP: deep/wide native rendering requires --office; selection bounds completed.");
            return;
        }
        await Native(policy, directory);
    }

    static async Task Native(FilePolicy policy, string directory)
    {
        var evidence = new List<object>();
        string deep = Path.Combine(directory, "synthetic.xlsx");
        Fixture.Create(directory, 100_000);
        string wide = Path.Combine(directory, "wide.xlsx");
        Workbook(wide, "Wide", 1, 40, 400, (row, column) => Number(row * 1000 + column));
        string deepWide = Path.Combine(directory, "deep-wide.xlsx");
        Workbook(deepWide, "Wide", 1, 2000, 300, (row, column) => Number(row * 1000 + column));
        // B5001 depends on every row above a deep selection; its value must survive isolation.
        string dependent = Path.Combine(directory, "dependent.xlsx");
        Workbook(dependent, "Data", 1, 5010, 2, (row, column) =>
            column == 1 && row <= 5000 ? Number(row)
            : column == 2 && row == 5001 ? "><f>SUM(A1:A5000)</f><v>12502500</v>"
            : null);
        string crossing = Path.Combine(directory, "crossing-merge.xlsx");
        Workbook(crossing, "Data", 1, 5010, 2, (row, column) => row % 7 == 0 ? Number(row) : null, merge: "A4985:B4995");
        // A legacy array formula A4988:A4992 also crosses the top edge of A4990:B5010.
        string crossingArray = Path.Combine(directory, "crossing-array.xlsx");
        Workbook(crossingArray, "Data", 1, 5010, 2, (row, column) =>
            column != 1 ? null
            : row == 4988 ? "><f t='array' ref='A4988:A4992'>ROW(A1:A5)</f><v>1</v>"
            : row is > 4988 and <= 4992 ? Number(row - 4987)
            : row % 7 == 0 ? Number(row) : null);
        // Two charts anchored inside a deep selection: the left one reads data inside the
        // selection, the right one reads rows above it, which isolation clears.
        string deepCharts = Path.Combine(directory, "deep-charts.xlsx");
        int[] units = [10, 20, 15];
        Workbook(deepCharts, "Charts", 1, 5020, 2, (row, column) =>
        {
            int quarter = row is >= 10 and <= 12 ? row - 9 : row is >= 5001 and <= 5003 ? row - 5000 : 0;
            if (quarter == 0) return row % 50 == 0 && column == 1 ? Number(row) : null;
            return column == 1 ? $" t='inlineStr'><is><t>Q{quarter}</t></is>" : Number(units[quarter - 1]);
        }, trailing: "<drawing r:id='chartDrawing'/>");
        AddCharts(deepCharts, "Charts",
            (5000, 5015, 3, 8, "$A$5001:$A$5003", "$B$5001:$B$5003"),
            (5000, 5015, 9, 14, "$A$10:$A$12", "$B$10:$B$12"));
        var revisions = new[] { deep, wide, deepWide, dependent, crossing, crossingArray, deepCharts }.ToDictionary(p => p, Revision);
        uint clipboard = GetClipboardSequenceNumber();

        using (var tools = new Tools(policy))
        {
            double lastMs = 0;
            async Task<JsonElement> Render(string path, string sheet, string range, string label, int[]? pages = null)
            {
                var clock = Stopwatch.StartNew();
                var data = Data(await tools.RenderRange(path, sheet, range, pages: pages));
                double ms = lastMs = clock.Elapsed.TotalMilliseconds;
                var native = data.GetProperty("native");
                int pageCount = data.GetProperty("target").GetProperty("pdfPageCount").GetInt32();
                evidence.Add(new { label, path = Path.GetFileName(path), sheet, range, totalMs = ms, openMs = native.GetProperty("openMs").GetDouble(), exportMs = native.GetProperty("exportMs").GetDouble(), pdfPageCount = pageCount, method = data.GetProperty("method").GetString() });
                Console.WriteLine($"MEASURE: {label} {range}: total {ms:F0} ms, open {native.GetProperty("openMs").GetDouble():F0} ms, export {native.GetProperty("exportMs").GetDouble():F0} ms, {pageCount} PDF page(s)");
                Check(native.GetProperty("ownedProcessExited").GetBoolean(), label + " completes and the owned Excel exits");
                var artifacts = data.GetProperty("artifacts");
                for (int i = 0; i < artifacts.GetArrayLength(); i++)
                {
                    var image = await tools.GetRenderArtifact(artifacts[i].GetProperty("id").GetString()!);
                    Data(image);
                    await File.WriteAllBytesAsync(Path.Combine(directory, label + "-page" + artifacts[i].GetProperty("page").GetInt32() + ".png"), image.Content.OfType<ImageContentBlock>().Single().DecodedData.ToArray());
                }
                return data;
            }
            static int PageCount(JsonElement data) => data.GetProperty("target").GetProperty("pdfPageCount").GetInt32();

            var deepData = await Render(deep, "Data", "A99990:J100020", "deep-100k");
            Check(PageCount(deepData) == 1 && deepData.GetProperty("method").GetString()!.Contains("isolated") && lastMs < DeepBudget.TotalMilliseconds, "deep selection on the 100,000-row fixture renders one page within " + DeepBudget.TotalSeconds + " s");
            string pdf = Path.Combine(directory, "deep-100k.pdf");
            var exported = Data(await tools.ExportPdf(deep, pdf, "Data", "A99990:J100020"));
            Check(exported.GetProperty("output").GetProperty("pageCount").GetInt32() == 1 && File.Exists(pdf), "deep export_pdf publishes one page");
            Check(PageCount(await Render(deep, "Data", "A50000:J50031", "mid-100k")) == 1, "mid-sheet selection with populated rows below renders one page");
            var tall = await Render(deep, "Data", "A90001:A100000", "tall-10000-cells", [2, 1]);
            Check(PageCount(tall) > 1 && tall.GetProperty("artifacts").GetArrayLength() == 2, "selection too tall for one page paginates down and returns requested pages");
            string tallPdf = Path.Combine(directory, "tall-10000-cells.pdf");
            var tallExport = Data(await tools.ExportPdf(deep, tallPdf, "Data", "A90001:A100000"));
            Check(tallExport.GetProperty("output").GetProperty("pageCount").GetInt32() == PageCount(tall) && await Pdf.PageCountAsync(tallPdf) == PageCount(tall), "tall export_pdf publishes every page");
            var top = await Render(deep, "Data", "A1:J31", "top-100k");
            Check(PageCount(top) == 1 && !top.GetProperty("method").GetString()!.Contains("isolated"), "top-of-sheet selections keep the original one-page path");
            Check(PageCount(await Render(wide, "Wide", "JA1:KZ20", "wide-past-256")) == 1, "selection past column 256 renders");
            Check(PageCount(await Render(deepWide, "Wide", "JA1990:KZ2000", "deep-and-wide")) == 1, "deep selection past column 256 renders");
            Check(PageCount(await Render(dependent, "Data", "A4990:B5010", "dependent-formula")) == 1, "formula depending on cleared rows keeps its value (worker value guard)");
            Check(PageCount(await Render(deepCharts, "Charts", "A4999:O5020", "deep-charts")) == 1, "charts anchored in a deep selection render (visual review: both charts keep their bars after isolation)");
            Error(await tools.RenderRange(crossing, "Data", "A4990:B5010"), "selection_boundary", "merged area crossing the top edge of a deep selection refused");
            Error(await tools.RenderRange(crossingArray, "Data", "A4990:B5010"), "selection_boundary", "array formula crossing the top edge of a deep selection refused");
            Check(!Office.Busy, "native lane released after deep render tests");
            Data(await tools.ClearRenderCache());
        }
        Check(revisions.All(pair => Revision(pair.Key) == pair.Value), "deep and wide rendering leaves every source unchanged");
        Console.WriteLine("INFO: clipboard sequence " + (GetClipboardSequenceNumber() == clipboard ? "unchanged" : "changed (another process may have used the clipboard)") + " across native rendering");
        Check(!policy.InternalDirectories.Any() && !Office.NativeQuarantined, "render artifacts released and no quarantine");
        await File.WriteAllTextAsync(Path.Combine(directory, "deep-render-evidence.json"), JsonSerializer.Serialize(evidence, Program.Json));
        Console.WriteLine("VISUAL REVIEW: deep/mid/tall/top/wide/deep-and-wide/dependent-formula PNGs in " + directory);
    }
}
