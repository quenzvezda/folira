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

    static XElement FieldRun(string? type = null, string? instruction = null)
        => new(ReadingPackage.W + "r", type is not null
            ? new XElement(ReadingPackage.W + "fldChar", new XAttribute(ReadingPackage.W + "fldCharType", type))
            : new XElement(ReadingPackage.W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), instruction));

    static XElement ResultRun(string text) => new(ReadingPackage.W + "r", new XElement(ReadingPackage.W + "t", text));

    // A complex field whose instruction is split over the given runs, with a stored result.
    static XElement[] FieldRuns(string result, params string[] instruction)
        => [FieldRun("begin"), .. instruction.Select(i => FieldRun(instruction: i)), FieldRun("separate"), ResultRun(result), FieldRun("end")];

    // In-document fields of a typical specification: table of contents, captions, cross-references.
    static void AddDocumentFields(XDocument x)
    {
        var w = ReadingPackage.W;
        var body = x.Root!.Element(w + "body")!;
        var first = body.Elements(w + "p").First();
        first.AddBeforeSelf(
            new XElement(w + "p", FieldRuns("Preview with hyperlinks 1", " TOC \\o \"1-3\" \\h \\z \\u ")),
            new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "Page ")), FieldRuns("1", " PAGE", "REF _Toc1 \\h "), ResultRun(" end")));
        var last = body.Elements(w + "p").Last();
        last.AddAfterSelf(
            new XElement(w + "p", new XElement(w + "bookmarkStart", new XAttribute(w + "id", "1"), new XAttribute(w + "name", "_Ref1")), ResultRun("Table "),
                FieldRuns("1", " SEQ Table \\* ARABIC "), new XElement(w + "bookmarkEnd", new XAttribute(w + "id", "1"))),
            new XElement(w + "p", ResultRun("See "), FieldRuns("Table 1", " REF _Ref1 \\h "), ResultRun(" on page "), FieldRuns("1", " PAGE", "REF _Ref1 \\h ")),
            new XElement(w + "p", FieldRuns("Jump", " HYPERLINK \\l \"_Ref1\" "), FieldRuns("Title", " DOCPROPERTY  Title "),
                new XElement(w + "fldSimple", new XAttribute(w + "instr", " PAGE   \\* MERGEFORMAT "), ResultRun("1"))));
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
        string fields = Path.Combine(directory, "preview-fields.docx");
        File.Copy(linked, fields);
        Rewrite(fields, "word/document.xml", AddDocumentFields);
        Check(Previewable(fields), "render/export pre-check accepts TOC, PAGEREF split across runs, SEQ, REF, internal HYPERLINK, DOCPROPERTY and PAGE with switches");
        Error(await tools.RenderPages(fields, [1]), "backend_unavailable", "render_pages of a document with in-document fields passes the pre-check");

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
            ("an INCLUDETEXT instruction split across runs", p => Rewrite(p, "word/document.xml", x => x.Descendants(ReadingPackage.W + "p").Last().Add(FieldRuns("x", " INCLUDE", "TEXT \"C:\\\\synthetic.docx\" ")))),
            ("an INCLUDETEXT field among supported fields", p => Rewrite(p, "word/document.xml", x => { AddDocumentFields(x); x.Descendants(ReadingPackage.W + "p").Last().Add(FieldRuns("x", " INCLUDETEXT \"C:\\\\synthetic.docx\" ")); })),
            ("a DDEAUTO simple field", p => Rewrite(p, "word/document.xml", x => x.Descendants(ReadingPackage.W + "p").Last().Add(
                new XElement(ReadingPackage.W + "fldSimple", new XAttribute(ReadingPackage.W + "instr", " DDEAUTO synthetic \"x\" "))))),
            ("a field nested inside an instruction", p => Rewrite(p, "word/document.xml", x => x.Descendants(ReadingPackage.W + "p").Last().Add(
                [FieldRun("begin"), .. FieldRuns("REF", " QUOTE \"REF\" "), FieldRun(instruction: " _Ref1 "), FieldRun("separate"), ResultRun("x"), FieldRun("end")]))),
            ("instruction text outside a field", p => Rewrite(p, "word/document.xml", x => x.Descendants(ReadingPackage.W + "p").Last().Add(FieldRun(instruction: " PAGE ")))),
            ("an unbalanced field", p => Rewrite(p, "word/document.xml", x => x.Descendants(ReadingPackage.W + "p").Last().Add(FieldRun("begin"), FieldRun(instruction: " PAGE ")))),
            ("a FILENAME field among supported fields", p => Rewrite(p, "word/document.xml", x => { AddDocumentFields(x); x.Descendants(ReadingPackage.W + "p").First().Add(FieldRuns("x", " FILENAME \\p ")); })),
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
        string fields = Path.Combine(directory, "native-fields.docx");
        File.Copy(linked, fields);
        Rewrite(fields, "word/document.xml", AddDocumentFields);
        string before = Revision(fields);
        var fieldPreview = Data(await tools.RenderPages(fields, [1]));
        Check(fieldPreview.GetProperty("artifacts").GetArrayLength() == 1 && fieldPreview.GetProperty("native").GetProperty("printFieldUpdatesDisabled").GetBoolean() && Revision(fields) == before,
            "owned Word renders a document with TOC, SEQ, REF, PAGEREF, internal HYPERLINK and DOCPROPERTY fields without changing it");
        string fieldsPdf = Path.Combine(directory, "native-fields.pdf");
        Check(Data(await tools.ExportPdf(fields, fieldsPdf)).GetProperty("output").GetProperty("pageCount").GetInt32() >= 1 && File.Exists(fieldsPdf), "export_pdf publishes a document with in-document fields");
        string pdf = Path.Combine(directory, "native-links.pdf");
        var export = Data(await tools.ExportPdf(linked, pdf));
        Check(File.Exists(pdf) && export.GetProperty("output").GetProperty("pageCount").GetInt32() >= 1, "export_pdf publishes a document with hyperlinks");
        bool annotated = File.ReadAllText(pdf, System.Text.Encoding.Latin1).Contains("example.invalid/preview", StringComparison.Ordinal);
        Console.WriteLine("INFO: exported PDF " + (annotated ? "contains" : "does not visibly contain (compressed objects)") + " the hyperlink target as a link annotation");
    }
}
