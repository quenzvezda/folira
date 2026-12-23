using System.IO.Compression;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using static Folira.ReadingPackage;

namespace Folira;

// Pictures of a workbook: placed in cells (stored as #VALUE! with rich value metadata, in the
// layout Microsoft 365 writes) and floating in drawings.
public static partial class ExcelDirectVerification
{
    const string RichData = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

    static object ImageChecks(string directory, Tools tools)
    {
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz8AAAAASUVORK5CYII=");
        byte[] jpeg = [255, 216, 255, 224, 1, 2, 3, 4], other = [.. png, 0];
        static string Picture(string address, int number) => $"<c r='{address}' t='e' vm='{number}'><v>#VALUE!</v></c>";
        static string Marker(string name, int column, int row) => $"<xdr:{name}><xdr:col>{column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{name}>";
        static string Pic(string name, string blip, string alt = "") => $"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id='2' name='{name}'{(alt == "" ? "" : $" descr='{alt}'")}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip {blip}/></xdr:blipFill><xdr:spPr/></xdr:pic>";
        static string Relationship(string id, string target, string more = "") => $"<Relationship Id='{id}' Type='{R}/image' Target='{target}'{more}/>";

        // Values 1, 2 and 5 are pictures (5 repeats the image of 1), 3 is another rich value, 4 a broken chain.
        string metadata = $"<metadata xmlns='{S}' xmlns:xlrd='{RichData}'><metadataTypes count='2'><metadataType name='XLDAPR'/><metadataType name='XLRICHVALUE'/></metadataTypes><futureMetadata name='XLRICHVALUE'>"
            + string.Concat(Enumerable.Range(0, 5).Select(i => $"<bk><extLst><ext uri='{{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}}'><xlrd:rvb i='{i}'/></ext></extLst></bk>")) + "</futureMetadata><valueMetadata>"
            + string.Concat(Enumerable.Range(0, 5).Select(i => $"<bk><rc t='2' v='{i}'/></bk>")) + "</valueMetadata></metadata>";
        var parts = new Dictionary<string, (string, string?)>
        {
            ["xl/metadata.xml"] = (metadata, null),
            ["xl/richData/rdrichvalue.xml"] = ($"<rvData xmlns='{RichData}'><rv s='0'><v>0</v><v>5</v></rv><rv s='1'><v>1</v><v>5</v><v>A &lt;login&gt; page</v></rv><rv s='2'><v>0</v><v>8</v></rv><rv s='0'><v>99</v><v>5</v></rv><rv s='0'><v>2</v><v>5</v></rv></rvData>", null),
            ["xl/richData/rdrichvaluestructure.xml"] = ($"<rvStructures xmlns='{RichData}'><s t='_localImage'><k n='_rvRel:LocalImageIdentifier' t='i'/><k n='CalcOrigin' t='i'/></s><s t='_localImage'><k n='_rvRel:LocalImageIdentifier' t='i'/><k n='CalcOrigin' t='i'/><k n='Text' t='s'/></s><s t='_error'><k n='colOffset' t='i'/><k n='errorType' t='i'/></s></rvStructures>", null),
            ["xl/richData/richValueRel.xml"] = ($"<richValueRels xmlns='http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel' xmlns:r='{R}'><rel r:id='a'/><rel r:id='b'/><rel r:id='a'/></richValueRels>", null),
            ["xl/richData/_rels/richValueRel.xml.rels"] = ($"<Relationships xmlns='{P}'>{Relationship("a", "../media/image1.png")}{Relationship("b", "../media/image2.jpg")}</Relationships>", null),
            ["xl/drawings/drawing1.xml"] = ($"<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='{A}' xmlns:r='{R}'>"
                + $"<xdr:twoCellAnchor>{Marker("from", 3, 1)}{Marker("to", 5, 7)}{Pic("Picture 1", "r:embed='p1'", "Evidence")}<xdr:clientData/></xdr:twoCellAnchor>"
                + $"<xdr:oneCellAnchor>{Marker("from", 0, 9)}<xdr:ext cx='1' cy='1'/><xdr:grpSp>{Pic("Grouped", "r:embed='p2'")}</xdr:grpSp><xdr:clientData/></xdr:oneCellAnchor>"
                + $"<xdr:oneCellAnchor>{Marker("from", 1, 9)}<xdr:ext cx='1' cy='1'/>{Pic("Linked", "r:link='p3'")}<xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>", null),
            ["xl/drawings/_rels/drawing1.xml.rels"] = ($"<Relationships xmlns='{P}'>{Relationship("p1", "../media/image3.png")}{Relationship("p2", "../media/image4.gif")}{Relationship("p3", "https://example.invalid/x.png", " TargetMode='External'")}</Relationships>", null),
        };
        string relationships = $"<Relationship Id='m1' Type='{R}/sheetMetadata' Target='metadata.xml'/><Relationship Id='m2' Type='http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue' Target='richData/rdrichvalue.xml'/>"
            + "<Relationship Id='m3' Type='http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure' Target='richData/rdrichvaluestructure.xml'/><Relationship Id='m4' Type='http://schemas.microsoft.com/office/2022/10/relationships/richValueRel' Target='richData/richValueRel.xml'/>";
        string Build(string name, string? broken = null, byte[]? first = null)
        {
            string file = Path.Combine(directory, name);
            Package(file,
            [
                new("Evidence", Sheet(TextRow(1, "Key", "Image", "Second") + $"<row r='2'>{Text("A2", "CASE-1")}{Picture("B2", 1)}{Picture("C2", 2)}</row><row r='3'>{Text("A3", "CASE-2")}{Picture("B3", 3)}{Picture("C3", 4)}</row>"
                    + $"<row r='4'>{Text("A4", "CASE-3")}{Picture("B4", 5)}<c r='C4' t='e'><v>#VALUE!</v></c></row><row r='5'>{Picture("B5", 77)}</row>", "<drawing r:id='d1'/>"), $"<Relationship Id='d1' Type='{R}/drawing' Target='../drawings/drawing1.xml'/>"),
                new("Plain", Sheet(TextRow(1, "Nothing here")))
            ], "", broken is null ? parts : new(parts) { [broken] = ("<broken", null) }, relationships);
            using var zip = ZipFile.Open(file, ZipArchiveMode.Update);
            foreach (var (part, bytes) in new[] { ("image1.png", first ?? png), ("image2.jpg", jpeg), ("image3.png", other), ("image4.gif", "GIF89a"u8.ToArray()), ("unused.png", png) })
            {
                using var stream = zip.CreateEntry("xl/media/" + part).Open();
                stream.Write(bytes);
            }
            return file;
        }
        string path = Build("images.xlsx"), before = Hash(path), revision = Revision(path);

        JsonElement Values(string file) => Items(tools.Read(file, ranges: [new("Evidence", "A2:C5")]).Result);
        var rows = Values(path);
        string first = "{\"image\":\"xl/media/image1.png\",\"bytes\":" + png.Length + "}";
        Check(rows[0].GetProperty("values")[1].GetRawText() == first && rows[2].GetProperty("values")[1].GetRawText() == first
            && rows[0].GetProperty("values")[2].GetRawText() == "{\"image\":\"xl/media/image2.jpg\",\"bytes\":8,\"altText\":\"A <login> page\"}" && !rows[0].TryGetProperty("notes", out _),
            "read shows a picture placed in a cell by image name, size and alternative text; one image can fill several cells");
        const string error = "{\"error\":\"#VALUE!\"}";
        Check(new[] { rows[1].GetProperty("values")[1], rows[1].GetProperty("values")[2], rows[2].GetProperty("values")[2], rows[3].GetProperty("values")[1] }.All(v => v.GetRawText() == error),
            "a real #VALUE!, another rich value, a broken chain and an unknown metadata index stay errors");
        var compact = Items(tools.Read(path, ranges: [new("Evidence", "B2")], format: "compact").Result)[0].GetProperty("cell");
        Check(compact.GetProperty("ValueType").GetString() == "image" && compact.GetProperty("RawValue").GetString() == "#VALUE!" && compact.GetProperty("Image").GetProperty("part").GetString() == "xl/media/image1.png",
            "compact cells have ValueType image, the image and the stored #VALUE!");
        Check(Items(tools.FindRows(path, ["Evidence"], "Key", "CASE-1", ["Image"]).Result).EnumerateArray().Last().GetProperty("values").GetProperty("Image").GetRawText() == first, "find_rows shows pictures the same way");
        var search = Items(tools.Search(path, "#VALUE!").Result).EnumerateArray().First(i => i.TryGetProperty("summary", out _) && i.GetProperty("sheet").GetString() == "Evidence");
        Check(search.GetProperty("matchCount").GetInt32() == 4, "a search for #VALUE! finds errors, not pictures: " + search.GetProperty("matchCount"));

        var sheets = Items(tools.Inspect(path).Result);
        Check(sheets[0].GetProperty("imageCells").GetInt32() == 3 && sheets[0].GetProperty("floatingImages").GetInt32() == 3 && !sheets[1].TryGetProperty("imageCells", out _) && !sheets[1].TryGetProperty("floatingImages", out _), "inspect counts pictures in cells and floating ones, only where there are any");
        var structures = Items(tools.Inspect(path, detail: "structures").Result).EnumerateArray().Where(i => i.TryGetProperty("structure", out _) && i.TryGetProperty("sheet", out var s) && s.GetString() == "Evidence").ToArray();
        var images = structures.Where(i => i.GetProperty("structure").GetString() == "image").ToArray();
        Check(structures[0].GetProperty("images").GetRawText() == "{\"count\":6,\"listed\":6,\"truncated\":false,\"inCells\":3,\"floating\":3}"
            && images.Take(3).Select(i => i.GetProperty("cell").GetString()).SequenceEqual(["B2", "C2", "B4"]) && images.Take(3).All(i => i.GetProperty("placement").GetString() == "cell"), "structures list the pictures placed in cells");
        Check(images[3].GetProperty("placement").GetString() == "floating" && images[3].GetProperty("cell").GetString() == "D2" && images[3].GetProperty("to").GetString() == "F8" && images[3].GetProperty("name").GetString() == "Picture 1"
            && images[3].GetProperty("altText").GetString() == "Evidence" && images[3].GetProperty("image").GetString() == "xl/media/image3.png" && images[4].GetProperty("cell").GetString() == "A10" && images[4].GetProperty("name").GetString() == "Grouped",
            "floating pictures carry their anchor cells, name and alternative text, also inside a group");
        Check(!images[5].TryGetProperty("image", out _) && !images[5].GetProperty("supported").GetBoolean() && !images[5].GetRawText().Contains("example.invalid"), "a linked picture is reported and not fetched");
        var capped = Items(tools.Inspect(path, detail: "structures", maxStructureItems: 4).Result).EnumerateArray().ToArray();
        Check(capped.Count(i => i.TryGetProperty("placement", out _)) == 4 && capped.Any(i => i.TryGetProperty("images", out var s) && s.GetProperty("truncated").GetBoolean() && s.GetProperty("count").GetInt32() == 6), "the image list is capped with its full count");

        CallToolResult Image(string image, string? expected = null) => tools.ReadWorkbookImage(path, image, expected ?? revision).Result;
        byte[] Bytes(CallToolResult result) => result.Content.OfType<ImageContentBlock>().Single().DecodedData.ToArray();
        var picture = Image("xl/media/image1.png");
        Check(Bytes(picture).SequenceEqual(png) && Data(picture).GetProperty("image").GetProperty("mimeType").GetString() == "image/png" && Data(picture).GetProperty("source").GetProperty("revision").GetString() == revision
            && Bytes(Image("xl/media/image2.jpg")).SequenceEqual(jpeg) && Bytes(Image("xl/media/image3.png")).SequenceEqual(other), "read_workbook_image returns the original bytes of pictures in cells and floating ones");
        Error(Image("xl/media/image4.gif"), "unsupported_structure", "an image other than PNG/JPEG is listed but not returned");
        foreach (string refused in new[] { "xl/media/unused.png", "xl/workbook.xml", "../secret.png", "" })
            Error(Image(refused), "invalid_input", "only images a cell or drawing uses are returned: " + refused);
        Error(Image("xl/media/image1.png", "sha256:stale"), "stale_revision", "an image of a changed workbook is refused");
        Error(Image("xl/media/image1.png", ""), "invalid_input", "an image needs the revision it was read with");
        string csv = Path.Combine(directory, "images.csv");
        File.WriteAllText(csv, "a,b\n1,2\n");
        Error(tools.ReadWorkbookImage(csv, "xl/media/image1.png", Revision(csv)).Result, "invalid_input", "a CSV file has no images");

        int Differences(string file) => Items(tools.Compare(path, file, new RangeSelection("Evidence", "A1:C5"), new RangeSelection("Evidence", "A1:C5")).Result).GetArrayLength();
        Check(Differences(Build("images-same.xlsx")) == 0 && Differences(Build("images-changed.xlsx", first: other)) == 2, "compare tells changed pictures from equal ones");
        foreach (string broken in parts.Keys.Where(k => k != "xl/drawings/drawing1.xml" && !k.Contains("drawing1")))
            Check(Values(Build("images-broken-" + Path.GetFileNameWithoutExtension(broken).Replace(".", "-") + ".xlsx", broken))[0].GetProperty("values")[1].GetRawText() == error, "an unreadable " + broken + " leaves the stored error");
        Check(!Items(tools.Inspect(Build("images-broken-drawing.xlsx", "xl/drawings/drawing1.xml")).Result)[0].TryGetProperty("floatingImages", out _), "an unreadable drawing does not stop inspect");
        Error(tools.EditWorkbook(path, Path.Combine(directory, "images-edit.xlsx"), revision, new([new("Evidence", [new("B2", text: "x")])])).Result, "unsupported_edit", "a cell holding a picture is not overwritten");
        Check(Hash(path) == before, "reading images leaves the workbook unchanged");
        return new { imageCells = 3, floating = 3 };
    }
}
