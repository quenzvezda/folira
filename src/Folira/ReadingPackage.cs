using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml;
using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace Folira;

// One {sheet, range} selection. sheet may be omitted (null) when the workbook has exactly one
// worksheet, or in read when its top-level sheet names the default. JSON binds through the
// parameterless constructor, so the input schema requires range only.
public record RangeSelection
{
    [JsonConstructor]
    public RangeSelection() { }
    [System.Diagnostics.CodeAnalysis.SetsRequiredMembers]
    public RangeSelection(string? sheet, string range) { Sheet = sheet; Range = range; }
    [JsonPropertyName("sheet")] public string? Sheet { get; init; }
    [JsonPropertyName("range")] public required string Range { get; init; }
}
public record StoredCell(string Address, string? RawValue, string? Value, string ValueType, string? Formula, string? FormulaType, string? FormulaReference, string? SharedFormulaIndex, string Semantics, string? NumberFormat, string? Interpretation, string? InterpretationStatus,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? DerivedFormula = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? DerivedFormulaStatus = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] CellImage? Image = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? FillColor = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool RowHidden = false);
public record SheetInfo(string Name, string Part, string State);

// Bounded read-only OpenXML subset; external relationships are never fetched.
public static class ReadingPackage
{
    internal static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    internal static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    internal static readonly XNamespace P = "http://schemas.openxmlformats.org/package/2006/relationships";
    internal const int MaxScanCells = 2_000_000;
    internal static XmlReader Reader(Stream stream) => XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 250_000_000 });
    internal static XDocument Load(ZipArchive zip, string part, long max = 32_000_000)
    {
        var e = zip.GetEntry(part) ?? throw new InvalidDataException("Missing package part");
        if (e.Length > max)
            throw new FoliraException("part_limit", "An XML part exceeds the supported read limit.", "Use a smaller supported document; metadata/body parts are limited to 32 MB.");
        using var r = Reader(e.Open());
        return XDocument.Load(r);
    }
    internal static ZipArchive Open(string path)
    {
        RefuseCompoundContainer(path);
        return Bounded(ZipFile.OpenRead(path));
    }
    internal static ZipArchive Bounded(ZipArchive z)
    {
        if (z.Entries.Count > 20000 || z.Entries.Sum(e => e.Length) > 1_000_000_000 || z.Entries.Select(e => e.FullName).Distinct(StringComparer.Ordinal).Count() != z.Entries.Count)
        {
            z.Dispose();
            throw new InvalidDataException("Package bounds/duplicate names");
        }
        return z;
    }
    internal static void RefuseCompoundContainer(string path)
    {
        // A CFB signature identifies a container, not encryption. Legacy/other CFB
        // renamed to .xlsx/.docx must receive the same truthful refusal.
        using var stream = File.OpenRead(path);
        Span<byte> header = stackalloc byte[8];
        if (stream.Read(header) == 8 && header.SequenceEqual(new byte[] { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 }))
            throw new FoliraException("unsupported_container", "Compound-file Office containers are unsupported; password-encrypted Office packages also use this container.", "For encrypted files, save an unencrypted .xlsx/.docx copy in Office before using Folira. Legacy or other compound files require conversion; no password prompt or Office activation was attempted.");
    }
    internal static string Resolve(string owner, XElement relation)
    {
        if ((string?)relation.Attribute("TargetMode") == "External")
            throw new FoliraException("external_relationship", "External relationships are not read.", "Use supported embedded package content.");
        string target = (string?)relation.Attribute("Target") ?? throw new InvalidDataException("Relationship target missing");
        if (target.Contains('\\') || target.Contains('?') || target.Contains('#') || target.Contains('%') || target.StartsWith("//", StringComparison.Ordinal) || target.Contains(':'))
            throw Unsupported("Escaped, query-bearing or non-package relationship targets are outside this reader subset.");
        var uri = new Uri(new Uri("https://package/" + owner), target);
        if (uri.Host != "package")
            throw new InvalidDataException("Invalid package target");
        return uri.AbsolutePath.TrimStart('/');
    }
    internal static string Rels(string part) => (part.Contains('/') ? part[..(part.LastIndexOf('/') + 1)] : "") + "_rels/" + part[(part.LastIndexOf('/') + 1)..] + ".rels";
    internal static List<XElement> Relationships(ZipArchive z, string part) => z.GetEntry(Rels(part)) is null ? [] : Load(z, Rels(part)).Root!.Elements(P + "Relationship").ToList();
    internal static void Kind(string path, string extension)
    {
        string actual = Path.GetExtension(path).ToLowerInvariant();
        if (actual == extension)
            return;
        if (actual is not (".xlsx" or ".docx" or ".pdf"))
            throw Contract.UnsupportedFormat(path, extension);
        throw new InputException($"This operation needs a {extension} path, not {actual}.",
            "inspect, read, search and compare accept workbooks and Word documents; other tools are per file type: use the one for this file type, or a path ending in " + extension + ".");
    }
    internal static FoliraException Unsupported(string message) => new("unsupported_structure", message, "Use a supported explicit selection and inspect the documented extraction scope.");
    internal static string Text(IEnumerable<XElement> nodes) => string.Concat(nodes.Select(n => n.Value));
    internal static void TextBound(string? value)
    {
        if (value?.Length > 64000)
            throw new FoliraException("item_limit", "A selected string exceeds 64000 characters; it has not been silently shortened.", "Choose a smaller supported selection or document.");
    }
    internal const int SheetRows = 1048576;
    static readonly Regex sheetAddress = new("^([A-Z]{1,3})([1-9][0-9]{0,6})$", RegexOptions.CultureInvariant), csvAddress = new("^([A-Z]{1,3})([1-9][0-9]{0,8})$", RegexOptions.CultureInvariant);
    internal static (int Col, int Row) Address(string address) => AddressIn(address, SheetRows);
    // maxRow is the sheet's last row: SheetRows for a worksheet, DelimitedText.MaxRecords for a CSV file.
    // (A separate name: an optional parameter would let Select(Address) bind the element index to it.)
    internal static (int Col, int Row) AddressIn(string address, int maxRow)
    {
        var m = (maxRow > SheetRows ? csvAddress : sheetAddress).Match(address);
        if (!m.Success)
            throw new InputException("A cell address must be an uppercase A1-style reference such as B7.");
        int c = m.Groups[1].Value.Aggregate(0, (n, x) => n * 26 + x - 'A' + 1), r = int.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
        if (c > 16384 || r > maxRow)
            throw new InputException(maxRow > SheetRows
                ? FormattableString.Invariant($"A cell address is outside the CSV sheet (columns A..XFD, rows 1..{maxRow}).")
                : "A cell address is outside the worksheet (columns A..XFD, rows 1..1048576).");
        return (c, r);
    }
    internal static string Column(int c)
    {
        string v = "";
        for (; c > 0; c = (c - 1) / 26)
            v = (char)('A' + (c - 1) % 26) + v;
        return v;
    }
    internal static (int C1, int R1, int C2, int R2) Rectangle(string range) => RectangleIn(range, SheetRows);
    internal static (int C1, int R1, int C2, int R2) RectangleIn(string range, int maxRow)
    {
        ArgumentNullException.ThrowIfNull(range);
        if (range.Length > 32)
            throw new InputException("A range must be at most 32 characters, such as A1:D20.");
        var pair = range.Split(':');
        if (pair.Length is < 1 or > 2)
            throw new InputException("A range must be one cell or a rectangle such as A1:D20.");
        var a = AddressIn(pair[0], maxRow);
        var b = AddressIn(pair[^1], maxRow);
        if (a.Col > b.Col || a.Row > b.Row || (long)(b.Col - a.Col + 1) * (b.Row - a.Row + 1) > 20000)
            throw new InputException("A range must run top-left to bottom-right and cover at most 20000 cells.");
        return (a.Col, a.Row, b.Col, b.Row);
    }
    internal static StoredCell Blank(string address) => new(address, null, null, "blank", null, null, null, null, "absent stored cell", null, null, null);
}
