using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace Folira;

public record CellValue(string Address, string? RawValue, string? Formula, string Semantics);
public static class Direct
{
    const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static XmlReader Reader(Stream stream) => XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 250_000_000 });
    public static object Read(string path, string sheet = "Data", int startRow = 1, int rowCount = 20)
    {
        path = Path.GetFullPath(path);
        if (startRow < 1 || rowCount is < 1 or > 100)
            throw new ArgumentOutOfRangeException(nameof(rowCount), "startRow >= 1, rowCount 1..100");
        var info = new FileInfo(path);
        ReadingPackage.RefuseCompoundContainer(path);
        using var zip = ZipFile.OpenRead(path);
        if (zip.Entries.Count > 20000 || zip.Entries.Sum(e => e.Length) > 1_000_000_000)
            throw new InvalidDataException("Package exceeds M0 limits");
        object content;
        if (Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            content = ReadSheet(zip, sheet, startRow, rowCount);
        else if (Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase))
        {
            using var r = Reader(zip.GetEntry("word/document.xml")!.Open());
            var paragraphs = new List<string>();
            int index = 0;
            bool truncated = false;
            while (r.Read())
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "p" && r.NamespaceURI == W)
                {
                    using var subtree = r.ReadSubtree();
                    var p = XElement.Load(subtree);
                    if (++index < startRow)
                        continue;
                    if (paragraphs.Count == rowCount)
                    {
                        truncated = true;
                        break;
                    }

                    var text = string.Concat(p.Descendants(XName.Get("t", W)).Select(t => t.Value));
                    paragraphs.Add(text.Length > 4000 ? text[..4000] + " [truncated]" : text);
                }

            content = new
            {
                paragraphs,
                startParagraph = startRow,
                truncated,
                scope = "main-body paragraphs including table-cell paragraphs; headers, notes, drawings and layout omitted"
            };
        }
        else
            throw new ArgumentException("Only .xlsx/.docx accepted");
        return new
        {
            path,
            revision = new
            {
                size = info.Length,
                lastWriteUtc = info.LastWriteTimeUtc,
                kind = "metadata fingerprint, not cryptographic identity"
            },
            content
        };
    }

    static object ReadSheet(ZipArchive zip, string sheet, int start, int count)
    {
        XDocument Load(string name)
        {
            using var r = Reader(zip.GetEntry(name)!.Open());
            return XDocument.Load(r);
        }

        var wb = Load("xl/workbook.xml");
        var node = wb.Descendants(XName.Get("sheet", S)).SingleOrDefault(s => (string?)s.Attribute("name") == sheet) ?? throw new ArgumentException("Sheet not found");
        string id = (string)node.Attribute(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"))!;
        string target = (string)Load("xl/_rels/workbook.xml.rels").Descendants().Single(n => (string?)n.Attribute("Id") == id).Attribute("Target")!;
        string entryPath = new Uri(new Uri("https://package/xl/workbook.xml"), target).AbsolutePath.TrimStart('/');
        var strings = new List<string>();
        if (zip.GetEntry("xl/sharedStrings.xml") is { } ss)
        {
            if (ss.Length > 32_000_000)
                throw new InvalidDataException("M0 shared-string limit 32 MB");
            using var sr = Reader(ss.Open());
            while (sr.Read())
                if (sr.NodeType == XmlNodeType.Element && sr.LocalName == "si")
                {
                    using var sub = sr.ReadSubtree();
                    strings.Add(string.Concat(XElement.Load(sub).Descendants(XName.Get("t", S)).Select(n => n.Value)));
                }
        }

        var cells = new List<CellValue>();
        bool truncated = false;
        using var reader = Reader(zip.GetEntry(entryPath)!.Open());
        while (reader.Read())
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                int row = int.Parse(reader.GetAttribute("r")!);
                if (cells.Count >= 2000)
                {
                    truncated = true;
                    break;
                }

                if (row < start)
                    continue;
                if (row >= start + count)
                {
                    truncated = true;
                    break;
                }

                using var sub = reader.ReadSubtree();
                var element = XElement.Load(sub);
                foreach (var c in element.Elements(XName.Get("c", S)))
                {
                    if (cells.Count >= 2000)
                    {
                        truncated = true;
                        break;
                    }

                    string? value = (string?)c.Element(XName.Get("v", S));
                    string? formula = (string?)c.Element(XName.Get("f", S));
                    if (formula?.Length > 4000)
                        formula = formula[..4000] + " [truncated]";
                    string? type = (string?)c.Attribute("t");
                    if (type == "s" && value != null)
                        value = strings[int.Parse(value)];
                    if (type == "inlineStr")
                        value = string.Concat(c.Descendants(XName.Get("t", S)).Select(n => n.Value));
                    if (value?.Length > 4000)
                        value = value[..4000] + " [truncated]";
                    cells.Add(new((string?)c.Attribute("r") ?? "?", value, formula, formula == null ? "stored value; number/date formatting not interpreted" : "stored formula + cached result; not recalculated"));
                }
            }

        return new
        {
            sheet,
            cells,
            truncated,
            limits = "100 rows / 2000 cells / 4000 characters per cell",
            unsupported = "styles/dates, comments, embedded objects, external values freshness"
        };
    }
}
