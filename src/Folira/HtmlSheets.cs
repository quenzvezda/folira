using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace Folira;

// One worksheet of an HTML file: an outermost table that is not a layout wrapper.
internal sealed class HtmlSheet(string name, int columns)
{
    public string Name { get; } = name;
    public int Columns { get; } = columns;
    public int Rows { get; set; }
    public string Area => "A1:" + ReadingPackage.Column(Math.Max(1, Columns)) + Math.Max(1, Rows).ToString(CultureInfo.InvariantCulture);
}

// The worksheets of an HTML file (HtmlConversion.ConvertSheets), written as an internal .xlsx
// snapshot that WorkbookReader reads like any workbook: table1, table2, ... in document order.
// Every cell with visible text is a string exactly as shown (no value inference, as for CSV); a
// colspan or rowspan is a merged area whose text is in its first cell, as in Excel. The parts
// carry the sheet names, so locators read table1#B7.
internal sealed class HtmlSheets(ZipArchive zip) : IDisposable
{
    public const string Prefix = "table";
    // The snapshot's file name tells WorkbookReader what it reads.
    public const string FileName = "converted.html-tables.xlsx";
    public const int MaxSheets = 1000;
    // Below the reader's limits for one part and for a whole package.
    internal static long MaxCharacters = 200_000_000;

    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    readonly StringBuilder text = new();
    readonly List<(int Column, int Row, int Columns, int Rows)> merged = [];
    StreamWriter? part;
    int row, column, sheets;
    long characters;

    public static bool Is(string path) => Path.GetFileName(path).Equals(FileName, StringComparison.OrdinalIgnoreCase);

    void Write(string xml)
    {
        if ((characters += xml.Length) > MaxCharacters) throw HtmlConversion.Limit(FormattableString.Invariant($"has tables of more than {MaxCharacters} characters of worksheet XML"));
        part!.Write(xml);
    }

    StreamWriter Entry(string name) => new(zip.CreateEntry(name, CompressionLevel.Fastest).Open(), new UTF8Encoding(false), 1 << 16);

    public void Open(HtmlSheet sheet)
    {
        if (++sheets > MaxSheets) throw HtmlConversion.Limit(FormattableString.Invariant($"has more than {MaxSheets} tables to read as sheets (it can still be read as a document)"));
        merged.Clear();
        row = 0;
        part = Entry(sheet.Name);
        Write("<worksheet xmlns=\"" + ReadingPackage.S.NamespaceName + "\"><sheetData>");
    }

    public void Row(int number)
    {
        if (number > ReadingPackage.SheetRows) throw HtmlConversion.Limit("has a table with more rows than a worksheet (1048576)");
        row = number;
        Write("<row r=\"" + number.ToString(CultureInfo.InvariantCulture) + "\">");
    }

    public void Cell(int atRow, int atColumn, int columns, int rows)
    {
        column = atColumn;
        text.Clear();
        if (columns > 1 || rows > 1) merged.Add((atColumn, atRow, columns, rows));
    }

    // One paragraph of the open cell; paragraphs are lines of its text.
    public void Text(IEnumerable<string> runs)
    {
        if (text.Length > 0) text.Append('\n');
        foreach (string run in runs) text.Append(run);
    }

    public void EndCell()
    {
        if (text.Length == 0) return;
        Write("<c r=\"" + ReadingPackage.Column(column) + row.ToString(CultureInfo.InvariantCulture) + "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
        Write(HtmlConversion.Escape(text.ToString()));
        Write("</t></is></c>");
        text.Clear();
    }

    public void EndRow() => Write("</row>");

    public void Close(HtmlSheet sheet)
    {
        Write("</sheetData>");
        // A rowspan may reach past the last row of its table.
        var areas = merged.Select(m => m with { Rows = Math.Min(m.Rows, sheet.Rows - m.Row + 1) }).Where(m => m.Columns > 1 || m.Rows > 1).ToArray();
        if (areas.Length > 0)
        {
            Write("<mergeCells>");
            foreach (var (atColumn, atRow, columns, rows) in areas)
                Write(FormattableString.Invariant($"<mergeCell ref=\"{ReadingPackage.Column(atColumn)}{atRow}:{ReadingPackage.Column(atColumn + columns - 1)}{atRow + rows - 1}\"/>"));
            Write("</mergeCells>");
        }
        Write("</worksheet>");
        part!.Dispose();
        part = null;
    }

    public void Finish(IReadOnlyList<HtmlSheet> written)
    {
        if (written.Count == 0)
            throw new FoliraException("sheet_not_found", "This HTML file has no data table (one-cell layout tables do not count), so it has no sheets.", "Read it as a document: inspect, read with startBlock and count, or search, without sheet arguments.");
        using (part = Entry("xl/workbook.xml"))
        {
            Write("<workbook xmlns=\"" + ReadingPackage.S.NamespaceName + "\" xmlns:r=\"" + Relationships + "\"><sheets>");
            for (int i = 0; i < written.Count; i++)
                Write(FormattableString.Invariant($"<sheet name=\"{written[i].Name}\" sheetId=\"{i + 1}\" r:id=\"rId{i + 1}\"/>"));
            Write("</sheets></workbook>");
        }
        using (part = Entry("xl/_rels/workbook.xml.rels"))
        {
            Write("<Relationships xmlns=\"" + ReadingPackage.P.NamespaceName + "\">");
            for (int i = 0; i < written.Count; i++)
                Write(FormattableString.Invariant($"<Relationship Id=\"rId{i + 1}\" Type=\"{Relationships}/worksheet\" Target=\"/{written[i].Name}\"/>"));
            Write("</Relationships>");
        }
        part = null;
    }

    public void Dispose() => part?.Dispose();
}
