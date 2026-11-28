using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

public static class ReadingFixtures
{
    internal static void Put(ZipArchive zip, string name, string xml)
    {
        zip.GetEntry(name)?.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(xml);
    }
    static string Cell(string address, string text) => $"<c r='{address}' t='inlineStr'><is><t>{System.Security.SecurityElement.Escape(text)}</t></is></c>";
    public static void Create(string directory)
    {
        Fixture.Create(directory, 100);
        string xlsx = Path.Combine(directory, "synthetic.xlsx");
        using (var z = ZipFile.Open(xlsx, ZipArchiveMode.Update))
        {
            Put(z, "xl/workbook.xml", $"<workbook xmlns='{S}' xmlns:r='{R}'><workbookPr date1904='0'/><sheets><sheet name='Data' sheetId='1' r:id='s1'/><sheet name='Shifted' sheetId='2' r:id='s2'/><sheet name='Ambiguous' sheetId='3' r:id='s3'/><sheet name='DuplicateHeader' sheetId='4' r:id='s4'/><sheet name='EmptyHidden' state='hidden' sheetId='5' r:id='s5'/><sheet name='Chart' sheetId='6' r:id='s6'/></sheets></workbook>");
            Put(z, "xl/_rels/workbook.xml.rels", $"<Relationships xmlns='{P}'>" + string.Concat(Enumerable.Range(1, 5).Select(i => $"<Relationship Id='s{i}' Type='{R}/worksheet' Target='worksheets/sheet{i}.xml'/>")) + $"<Relationship Id='s6' Type='{R}/chartsheet' Target='chartsheets/sheet1.xml'/><Relationship Id='styles' Type='{R}/styles' Target='styles.xml'/><Relationship Id='ss' Type='{R}/sharedStrings' Target='sharedStrings.xml'/></Relationships>");
            Put(z, "xl/styles.xml", $"<styleSheet xmlns='{S}'><numFmts count='2'><numFmt numFmtId='164' formatCode='[Red]0'/><numFmt numFmtId='165' formatCode='0 &quot;days&quot;'/></numFmts><cellXfs count='6'><xf numFmtId='0'/><xf numFmtId='14'/><xf numFmtId='20'/><xf numFmtId='46'/><xf numFmtId='164'/><xf numFmtId='165'/></cellXfs></styleSheet>");
            Put(z, "xl/sharedStrings.xml", $"<sst xmlns='{S}'><si><r><t>Rich </t></r><r><t>value</t></r><rPh sb='0' eb='4'><t>phonetic</t></rPh></si><si><t>CASE-001</t></si></sst>");
            string header = string.Concat(new[] { "Key", "Date", "Status", "Formula", "Flag", "Error", "Rich", "Inline", "ISO", "Owner" }.Select((h, i) => Cell(Column(i + 1) + "1", h)));
            Put(z, "xl/worksheets/sheet1.xml", $"<worksheet xmlns='{S}'><dimension ref='A1:Z99'/><sheetData><row r='1'>{header}</row><row r='2'><c r='A2' t='s'><v>1</v></c><c r='B2' s='1'><v>1462</v></c>{Cell("C2", "Ready")}<c r='D2'><f>B2+1</f><v>1463</v></c><c r='E2' t='b'><v>1</v></c><c r='F2' t='e'><v>#DIV/0!</v></c><c r='G2' t='s'><v>0</v></c><c r='H2' t='inlineStr'><is><r><t>Inline </t></r><r><t>Rich</t></r></is></c><c r='I2' t='d'><v>2026-11-28T12:00:00</v></c>{Cell("J2", "Avery")}</row><row r='3'>{Cell("A3", "CASE-002")}<c r='B3' s='1'><v>59</v></c><c r='C3' s='2'><v>0.5</v></c><c r='D3'><f t='shared' si='2' ref='D3:D4'>B3*2</f><v>118</v></c></row><row r='4'>{Cell("A4", "CASE-003")}<c r='B4' s='1'><v>60</v></c><c r='C4' s='3'><v>1.5</v></c><c r='D4'><f t='shared' si='2'/><v>120</v></c></row><row r='5'>{Cell("A5", "CASE-004")}<c r='B5' s='1'><v>61</v></c><c r='C5' s='4'><v>42</v></c><c r='D5'><f>1+1</f></c></row><row r='6'>{Cell("A6", "CASE-005")}<c r='B6' s='1'><v>1.5</v></c><c r='C6' s='5'><v>42</v></c></row><row r='7'>{Cell("A7", "CASE-DUP")}<c r='B7'><v>1</v></c></row><row r='8'>{Cell("A8", "CASE-DUP")}<c r='B8'><v>1.0</v></c></row></sheetData><mergeCells count='1'><mergeCell ref='K1:L1'/></mergeCells><legacyDrawing xmlns:r='{R}' r:id='vml'/></worksheet>");
            Put(z, "xl/worksheets/sheet2.xml", $"<worksheet xmlns='{S}'><sheetData><row r='2'>{Cell("B2", "Synthetic tracker")}</row><row r='4'>{Cell("B4", "Key")}{Cell("D4", "Status")}{Cell("F4", "Owner")}</row><row r='5'>{Cell("B5", "CASE-001")}{Cell("D5", "Ready")}{Cell("F5", "Avery")}</row></sheetData></worksheet>");
            Put(z, "xl/worksheets/sheet3.xml", $"<worksheet xmlns='{S}'><sheetData><row r='2'>{Cell("A2", "Key")}{Cell("B2", "Status")}</row><row r='3'>{Cell("A3", "Key")}{Cell("B3", "Status")}</row><row r='4'>{Cell("A4", "CASE-001")}{Cell("B4", "Ready")}</row></sheetData></worksheet>");
            Put(z, "xl/worksheets/sheet4.xml", $"<worksheet xmlns='{S}'><sheetData><row r='1'>{Cell("A1", "Key")}{Cell("B1", "Status")}{Cell("C1", "Status")}</row><row r='2'>{Cell("A2", "CASE-001")}{Cell("B2", "Ready")}</row></sheetData></worksheet>");
            Put(z, "xl/worksheets/sheet5.xml", $"<worksheet xmlns='{S}'><sheetData/></worksheet>");
            Put(z, "xl/chartsheets/sheet1.xml", $"<chartsheet xmlns='{S}'/>");
            Put(z, "xl/worksheets/_rels/sheet1.xml.rels", $"<Relationships xmlns='{P}'><Relationship Id='note' Type='{R}/comments' Target='../comments1.xml'/><Relationship Id='thread' Type='http://schemas.microsoft.com/office/2017/10/relationships/threadedComment' Target='../threadedComments/threadedComment1.xml'/></Relationships>");
            Put(z, "xl/comments1.xml", $"<comments xmlns='{S}'><authors><author>Synthetic Reviewer</author></authors><commentList><comment ref='A2' authorId='0'><text><r><t>Review </t></r><r><t>note</t></r></text></comment></commentList></comments>");
            Put(z, "xl/threadedComments/threadedComment1.xml", "<ThreadedComments xmlns='http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'><threadedComment ref='A2' personId='{00000000-0000-0000-0000-000000000001}' id='{00000000-0000-0000-0000-000000000002}'><text>Threaded synthetic text</text></threadedComment></ThreadedComments>");
            const string ct = "http://schemas.openxmlformats.org/package/2006/content-types";
            Put(z, "[Content_Types].xml", $"<Types xmlns='{ct}'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>" + string.Concat(Enumerable.Range(1, 5).Select(i => $"<Override PartName='/xl/worksheets/sheet{i}.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>")) + "<Override PartName='/xl/chartsheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml'/><Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/><Override PartName='/xl/sharedStrings.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'/><Override PartName='/xl/comments1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'/><Override PartName='/xl/threadedComments/threadedComment1.xml' ContentType='application/vnd.ms-excel.threadedcomments+xml'/></Types>");
        }
        File.Copy(xlsx, Path.Combine(directory, "dates1904.xlsx"));
        using (var z = ZipFile.Open(Path.Combine(directory, "dates1904.xlsx"), ZipArchiveMode.Update))
        {
            string Read(string part)
            {
                using var r = new StreamReader(z.GetEntry(part)!.Open());
                return r.ReadToEnd();
            }
            Put(z, "xl/workbook.xml", Read("xl/workbook.xml").Replace("date1904='0'", "date1904='1'"));
            Put(z, "xl/worksheets/sheet1.xml", Read("xl/worksheets/sheet1.xml").Replace("<v>1462</v>", "<v>0</v>"));
        }
        string docx = Path.Combine(directory, "synthetic.docx");
        using (var z = ZipFile.Open(docx, ZipArchiveMode.Update))
        {
            using var r = new StreamReader(z.GetEntry("word/document.xml")!.Open());
            string document = r.ReadToEnd();
            r.Dispose();
            document = document.Replace("<w:body>", "<w:body><w:p><w:pPr><w:pStyle w:val='Heading1'/></w:pPr><w:r><w:t>Synthetic Heading</w:t></w:r></w:p>");
            document = document.Replace("</w:body>", $"<w:p xmlns:a='{A}' xmlns:r='{R}'><w:r><w:t>Image paragraph</w:t><w:tab/><w:t>after tab</w:t><w:br/><w:t>after break</w:t><w:drawing><a:graphic><a:blip r:embed='image1'/><a:blip r:link='external1'/></a:graphic></w:drawing></w:r></w:p><w:sdt><w:sdtContent><w:p><w:r><w:t>Unsupported content control</w:t></w:r></w:p></w:sdtContent></w:sdt></w:body>");
            Put(z, "word/document.xml", document);
            const string ct = "http://schemas.openxmlformats.org/package/2006/content-types";
            using (var typesReader = new StreamReader(z.GetEntry("[Content_Types].xml")!.Open()))
            {
                var types = XDocument.Parse(typesReader.ReadToEnd());
                typesReader.Dispose();
                types.Root!.Add(new XElement(XName.Get("Default", ct), new XAttribute("Extension", "png"), new XAttribute("ContentType", "image/png")), new XElement(XName.Get("Override", ct), new XAttribute("PartName", "/word/styles.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")));
                Put(z, "[Content_Types].xml", types.ToString());
            }
            Put(z, "word/styles.xml", $"<w:styles xmlns:w='{W}'><w:style w:type='paragraph' w:styleId='Heading1'><w:name w:val='heading 1'/><w:pPr><w:outlineLvl w:val='0'/></w:pPr></w:style></w:styles>");
            Put(z, "word/_rels/document.xml.rels", $"<Relationships xmlns='{P}'><Relationship Id='image1' Type='{R}/image' Target='media/pixel.png'/><Relationship Id='external1' Type='{R}/image' Target='https://example.invalid/never-fetch.png' TargetMode='External'/><Relationship Id='styles' Type='{R}/styles' Target='styles.xml'/></Relationships>");
            using var img = z.CreateEntry("word/media/pixel.png").Open();
            img.Write(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz8AAAAASUVORK5CYII="));
        }
        File.Copy(docx, Path.Combine(directory, "changed.docx"));
        using (var z = ZipFile.Open(Path.Combine(directory, "changed.docx"), ZipArchiveMode.Update))
        {
            using var r = new StreamReader(z.GetEntry("word/document.xml")!.Open());
            string document = r.ReadToEnd();
            r.Dispose();
            Put(z, "word/document.xml", document.Replace("Synthetic Heading", "Changed Heading").Replace(">Ready<", ">Reviewed<"));
        }
    }
}
