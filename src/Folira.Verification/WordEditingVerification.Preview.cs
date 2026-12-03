using System.IO.Compression;
using System.Xml.Linq;

namespace Folira;

// Goal 6: render/export pre-check accepts exactly the Word web-hyperlink class.
public static partial class WordEditingVerification
{
    static async Task<string> PreviewFixture(Tools tools, string directory, string name)
    {
        string path = Path.Combine(directory, name + ".docx");
        Data(await tools.CreateWord(path, new(
        [
            new("heading", "Preview with hyperlinks"),
            new("paragraph", runs: [new("Web "), new("link", hyperlink: "https://example.invalid/preview"), new(" and "), new("mail", hyperlink: "mailto:review@example.invalid")]),
        ])));
        return path;
    }

    static void Rewrite(string path, string part, Action<XDocument> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        XDocument xml;
        using (var input = zip.GetEntry(part)!.Open())
            xml = XDocument.Load(input);
        change(xml);
        zip.GetEntry(part)!.Delete();
        using var output = zip.CreateEntry(part).Open();
        xml.Save(output);
    }

    static bool Previewable(string path)
    {
        try
        {
            RenderService.Preflight(path, false);
            return true;
        }
        catch (FoliraException e) when (e.Code == "unsupported_native_content")
        {
            return false;
        }
    }

    static async Task PreviewPrecheck(Tools tools, string directory)
    {
        string linked = await PreviewFixture(tools, directory, "preview-links");
        Check(Previewable(linked), "render/export pre-check accepts Folira-written http/https/mailto hyperlinks");
        Error(await tools.RenderPages(linked, [1]), "backend_unavailable", "render_pages of a hyperlink document passes the pre-check and stops only at the disabled Office backend");
        Error(await tools.ExportPdf(linked, Path.Combine(directory, "preview-links.pdf")), "backend_unavailable", "export_pdf of a hyperlink document passes the pre-check");

        var refused = new (string Label, Action<string> Change)[]
        {
            ("an external image relationship", p => Rewrite(p, "word/_rels/document.xml.rels", x => x.Root!.Add(new XElement(ReadingPackage.P + "Relationship", new XAttribute("Id", "img"),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"), new XAttribute("Target", "https://example.invalid/i.png"), new XAttribute("TargetMode", "External"))))),
            ("a hyperlink to a file URL", p => Rewrite(p, "word/_rels/document.xml.rels", x => x.Root!.Elements().First(r => ((string)r.Attribute("Type")!).EndsWith("/hyperlink")).SetAttributeValue("Target", "file:///C:/synthetic.docx"))),
            ("a hyperlink relationship also used as a picture source", p => Rewrite(p, "word/document.xml", x =>
            {
                string id = (string)x.Descendants(ReadingPackage.W + "hyperlink").First().Attribute(ReadingPackage.R + "id")!;
                x.Descendants(ReadingPackage.W + "p").Last().Add(new XElement(ReadingPackage.W + "r", new XElement(XName.Get("imagedata", "urn:schemas-microsoft-com:vml"), new XAttribute(ReadingPackage.R + "id", id))));
            })),
            ("a hyperlink relationship owned by the settings part", p =>
            {
                using var zip = ZipFile.Open(p, ZipArchiveMode.Update);
                using var writer = new StreamWriter(zip.CreateEntry("word/_rels/settings.xml.rels").Open());
                writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.invalid/\" TargetMode=\"External\"/></Relationships>");
            }),
            ("a HYPERLINK complex field", p => Rewrite(p, "word/document.xml", x => x.Descendants(ReadingPackage.W + "p").Last().Add(
                new XElement(ReadingPackage.W + "r", new XElement(ReadingPackage.W + "fldChar", new XAttribute(ReadingPackage.W + "fldCharType", "begin"))),
                new XElement(ReadingPackage.W + "r", new XElement(ReadingPackage.W + "instrText", " HYPERLINK \"https://example.invalid\" ")),
                new XElement(ReadingPackage.W + "r", new XElement(ReadingPackage.W + "fldChar", new XAttribute(ReadingPackage.W + "fldCharType", "end")))))),
        };
        foreach (var (label, change) in refused)
        {
            string path = Path.Combine(directory, "preview-refused-" + Guid.NewGuid().ToString("N")[..8] + ".docx");
            File.Copy(linked, path);
            change(path);
            Check(!Previewable(path), "pre-check refuses " + label);
            Error(await tools.RenderPages(path, [1]), "unsupported_native_content", "render_pages with " + label);
        }
        string workbook = Path.Combine(directory, "preview-links.xlsx");
        Data(await tools.CreateWorkbook(workbook, new([new("Data", [new("A1", text: "x")])])));
        Rewrite(workbook, "xl/_rels/workbook.xml.rels", x => x.Root!.Add(new XElement(ReadingPackage.P + "Relationship", new XAttribute("Id", "link"),
            new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"), new XAttribute("Target", "https://example.invalid/"), new XAttribute("TargetMode", "External"))));
        bool excelRefused = false;
        try
        {
            RenderService.Preflight(workbook, true);
        }
        catch (FoliraException)
        {
            excelRefused = true;
        }
        Check(excelRefused, "Excel previews keep refusing every external relationship, hyperlinks included");
    }

    // --office: Word renders and exports documents with hyperlinks, link updates disabled.
    static async Task NativePreview(Tools tools, string directory, string editedWordSaved)
    {
        string linked = await PreviewFixture(tools, directory, "native-links");
        foreach (string path in new[] { linked, editedWordSaved })
        {
            var data = Data(await tools.RenderPages(path, [1]));
            var native = data.GetProperty("native");
            Check(data.GetProperty("artifacts").GetArrayLength() == 1 && native.GetProperty("macrosDisabled").GetBoolean() && native.GetProperty("externalLinkUpdatesDisabled").GetBoolean()
                && native.GetProperty("printLinkUpdatesDisabled").GetBoolean() && native.GetProperty("printFieldUpdatesDisabled").GetBoolean(),
                "owned Word renders " + Path.GetFileName(path) + " with macros, link updates and print-time field updates disabled");
        }
        string pdf = Path.Combine(directory, "native-links.pdf");
        var export = Data(await tools.ExportPdf(linked, pdf));
        Check(File.Exists(pdf) && export.GetProperty("output").GetProperty("pageCount").GetInt32() >= 1, "export_pdf publishes a document with hyperlinks");
        bool annotated = File.ReadAllText(pdf, System.Text.Encoding.Latin1).Contains("example.invalid/preview", StringComparison.Ordinal);
        Console.WriteLine("INFO: exported PDF " + (annotated ? "contains" : "does not visibly contain (compressed objects)") + " the hyperlink target as a link annotation");
    }
}
