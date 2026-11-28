using System.IO.Compression;
using System.Text;
using System.Xml;

namespace Folira;

public static class Fixture
{
    public static void Create(string directory, int rows)
    {
        if (rows is < 10 or > 500000)
            throw new ArgumentOutOfRangeException(nameof(rows));
        Directory.CreateDirectory(directory);
        string xlsx = Path.Combine(directory, "synthetic.xlsx"), docx = Path.Combine(directory, "synthetic.docx");
        if (File.Exists(xlsx) || File.Exists(docx))
            throw new IOException("Fixture outputs already exist; use a fresh directory");
        const string ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        using (var zip = ZipFile.Open(xlsx, ZipArchiveMode.Create))
        {
            Put(zip, "[Content_Types].xml", $"<Types xmlns='{ct}'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/></Types>");
            Put(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/></Relationships>");
            Put(zip, "xl/workbook.xml", "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><sheets><sheet name='Data' sheetId='1' r:id='rId1'/></sheets></workbook>");
            Put(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'/></Relationships>");
            using var stream = zip.CreateEntry("xl/worksheets/sheet1.xml").Open();
            using var writer = new StreamWriter(stream, new UTF8Encoding(false));
            writer.Write("<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><cols><col min='1' max='1' width='18' customWidth='1'/><col min='2' max='12' width='12' customWidth='1'/></cols><sheetData>");
            for (int r = 1; r <= rows; r++)
            {
                writer.Write($"<row r='{r}'>");
                for (int c = 0; c < 12; c++)
                {
                    string address = $"{(char)('A' + c)}{r}";
                    if (r == 1 || c == 0 || c == 2)
                        writer.Write($"<c r='{address}' t='inlineStr'><is><t>{(r == 1 ? new[] { "Key", "Amount", "Status", "Double", "Owner", "Region", "Month", "Units", "Rate", "Total", "Score", "Flag" }[c] : c == 0 ? $"ITEM-{r - 1:D6}" : r % 3 == 0 ? "Ready" : "Pending")}</t></is></c>");
                    else if (c == 3)
                        writer.Write($"<c r='{address}'><f>B{r}*2</f><v>{(r + 1) * 2}</v></c>");
                    else
                        writer.Write($"<c r='{address}'><v>{r + c}</v></c>");
                }

                writer.Write("</row>");
            }

            writer.Write("</sheetData></worksheet>");
        }

        using (var zip = ZipFile.Open(docx, ZipArchiveMode.Create))
        {
            Put(zip, "[Content_Types].xml", $"<Types xmlns='{ct}'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/word/document.xml' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/></Types>");
            Put(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='word/document.xml'/></Relationships>");
            Put(zip, "word/document.xml", "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:body><w:p><w:r><w:t>Folira synthetic report</w:t></w:r></w:p><w:p><w:r><w:t>Public synthetic data. No real documents were used.</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w='9000' w:type='dxa'/></w:tblPr><w:tblGrid><w:gridCol w:w='4500'/><w:gridCol w:w='4500'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Result</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>ITEM-000001</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Ready</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:br w:type='page'/></w:r></w:p><w:p><w:r><w:t>SECOND PAGE: excluded from first-page preview.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w='11906' w:h='16838'/><w:pgMar w:top='1440' w:right='1440' w:bottom='1440' w:left='1440'/></w:sectPr></w:body></w:document>");
        }
    }

    static void Put(ZipArchive zip, string name, string text)
    {
        using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        w.Write(text);
    }
}
