using System.Globalization;
using System.IO.Compression;
using System.Text.Json.Serialization;
using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

/// <summary>
/// An embedded image: its package part, which read_workbook_image takes, and its size. Checksum
/// tells equal images apart from different ones without unpacking them (compare).
/// </summary>
public sealed record CellImage(
    [property: JsonPropertyName("part")] string Part,
    [property: JsonPropertyName("bytes")] long Bytes,
    [property: JsonPropertyName("altText"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? AltText,
    [property: JsonIgnore] uint Checksum);

// The original bytes of an embedded PNG or JPEG part, for read_word_image and read_workbook_image.
static class EmbeddedImages
{
    internal const int MaxBytes = 8_000_000;

    internal static (byte[] Bytes, string Mime) Read(ZipArchive zip, string part)
    {
        var entry = zip.GetEntry(part) ?? throw new InvalidDataException("Image missing");
        if (entry.Length > MaxBytes)
            throw new FoliraException("image_limit", "Embedded image exceeds 8 MB.", "Use a smaller supported embedded image.");
        using var buffer = new MemoryStream();
        using (var stream = entry.Open())
            stream.CopyTo(buffer);
        byte[] bytes = buffer.ToArray();
        string extension = Path.GetExtension(part).ToLowerInvariant();
        bool png = bytes.Length >= 8 && bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 });
        bool jpeg = bytes.Length >= 3 && bytes[0] == 255 && bytes[1] == 216 && bytes[2] == 255;
        if (extension == ".png" && png)
            return (bytes, "image/png");
        if (extension is ".jpg" or ".jpeg" && jpeg)
            return (bytes, "image/jpeg");
        throw Unsupported("Only signature-checked embedded PNG/JPEG extraction is supported; this is not image decoding or page rendering.");
    }
}

// Images of a workbook. A picture placed in a cell is stored as the error #VALUE! whose vm
// attribute leads to the image: metadata.xml valueMetadata -> futureMetadata XLRICHVALUE ->
// rdrichvalue.xml -> richValueRel.xml -> media part. A floating picture is anchored in the
// drawing part of its worksheet. A chain that does not lead to an embedded image leaves the
// cell as it is stored; nothing external is fetched.
public sealed partial class WorkbookReader
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    // Picture number (0-based vm) to its image; null where the value is not an embedded picture.
    CellImage?[]? cellImages;

    CellImage? ImageOf(string? valueMetadata)
    {
        if (valueMetadata is null || package is null || !int.TryParse(valueMetadata, NumberStyles.None, CultureInfo.InvariantCulture, out int index))
            return null;
        if (cellImages is null)
        {
            try { cellImages = LoadCellImages(); }
            catch (Exception e) when (e is FoliraException or InvalidDataException or XmlException) { cellImages = []; }
        }
        return index >= 1 && index <= cellImages.Length ? cellImages[index - 1] : null;
    }

    static int? Index(string? text) => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : null;
    static T? At<T>(IReadOnlyList<T> list, int? index) where T : class? => index is { } i && i < list.Count ? list[i] : null;

    // Rich data parts are found by relationship type; their elements by local name, because their
    // namespaces changed between Excel versions.
    CellImage?[] LoadCellImages()
    {
        var parts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var relation in Relationships(zip, "xl/workbook.xml"))
            if ((string?)relation.Attribute("Type") is { } type && type[(type.LastIndexOf('/') + 1)..] is var name && name is "sheetMetadata" or "rdRichValue" or "rdRichValueStructure" or "richValueRel")
                parts.TryAdd(type[(type.LastIndexOf('/') + 1)..], Resolve("xl/workbook.xml", relation));
        XElement? Root(string name) => parts.TryGetValue(name, out var part) && zip.GetEntry(part) is not null ? Load(zip, part).Root : null;
        if (Root("sheetMetadata") is not { } metadata || Root("rdRichValue") is not { } values || Root("rdRichValueStructure") is not { } structures || Root("richValueRel") is not { } relations)
            return [];
        static List<XElement> Children(XElement? parent, string name) => parent?.Elements().Where(e => e.Name.LocalName == name).ToList() ?? [];

        var types = metadata.Element(S + "metadataTypes")?.Elements(S + "metadataType").Select(t => (string?)t.Attribute("name") ?? "").ToList() ?? [];
        var rich = metadata.Elements(S + "futureMetadata").FirstOrDefault(f => (string?)f.Attribute("name") == "XLRICHVALUE")?.Elements(S + "bk").ToList() ?? [];
        var richValues = Children(values, "rv");
        // Per structure of a picture: the positions of the image number and of the alternative text.
        var pictures = Children(structures, "s").Select(s =>
        {
            var keys = Children(s, "k").Select(k => (string?)k.Attribute("n")).ToList();
            return (string?)s.Attribute("t") == "_localImage" ? new { Image = keys.IndexOf("_rvRel:LocalImageIdentifier"), Text = keys.IndexOf("Text") } : null;
        }).ToList();
        var targets = Relationships(zip, parts["richValueRel"]).Where(r => (string?)r.Attribute("TargetMode") != "External").ToLookup(r => (string?)r.Attribute("Id"), StringComparer.Ordinal);
        var images = Children(relations, "rel").Select(r => targets[(string?)r.Attribute(R + "id")].FirstOrDefault()).ToList();

        CellImage? Image(XElement block)
        {
            var record = block.Elements(S + "rc").FirstOrDefault(rc => Index((string?)rc.Attribute("t")) is >= 1 and int type && type <= types.Count && types[type - 1] == "XLRICHVALUE");
            var link = At(rich, Index((string?)record?.Attribute("v")))?.Descendants().FirstOrDefault(e => e.Name.LocalName == "rvb");
            var value = At(richValues, Index((string?)link?.Attribute("i")));
            if (value is null || At(pictures, Index((string?)value.Attribute("s"))) is not { Image: >= 0 } structure)
                return null;
            var fields = Children(value, "v");
            string? text = structure.Text >= 0 ? At(fields, structure.Text)?.Value : null;
            return At(images, Index(At(fields, structure.Image)?.Value)) is { } relation ? Picture(parts["richValueRel"], relation, text) : null;
        }
        return metadata.Element(S + "valueMetadata")?.Elements(S + "bk").Select(Image).ToArray() ?? [];
    }

    CellImage? Picture(string owner, XElement relation, string? altText)
    {
        if (((string?)relation.Attribute("Type"))?.EndsWith("/image", StringComparison.Ordinal) != true)
            return null;
        string part = Resolve(owner, relation);
        return zip.GetEntry(part) is { } entry ? new(part, entry.Length, string.IsNullOrWhiteSpace(altText) ? null : Clip(altText).Text, entry.Crc32) : null;
    }

    sealed record FloatingImage(string Drawing, string? From, string? To, string? Name, CellImage? Image, string? AltText);

    // Pictures of a worksheet's drawing in stored order, also those in groups and shape fills.
    // Image is null for a linked picture. Unreadable drawings hold no image that could be shown.
    List<FloatingImage> FloatingImages(SheetInfo sheet)
    {
        var found = new List<FloatingImage>();
        if (package is null || htmlTables)
            return found;
        foreach (var relation in Relationships(zip, sheet.Part).Where(r => ((string?)r.Attribute("Type"))?.EndsWith("/drawing", StringComparison.Ordinal) == true))
            try
            {
                string drawing = Resolve(sheet.Part, relation);
                if (zip.GetEntry(drawing) is null)
                    continue;
                var targets = Relationships(zip, drawing).ToLookup(r => (string?)r.Attribute("Id"), StringComparer.Ordinal);
                foreach (var anchor in Load(zip, drawing).Root?.Elements().Where(e => e.Name.Namespace == Xdr) ?? [])
                    foreach (var blip in anchor.Descendants(A + "blip").Where(b => !b.Ancestors(WordMarkup.Mc + "Fallback").Any()))
                    {
                        var properties = blip.Ancestors().TakeWhile(a => a != anchor).Elements().Elements(Xdr + "cNvPr").FirstOrDefault();
                        string? text = (string?)properties?.Attribute("descr");
                        var target = (string?)blip.Attribute(R + "embed") is { } id ? targets[id].FirstOrDefault(r => (string?)r.Attribute("TargetMode") != "External") : null;
                        found.Add(new(drawing, Corner(anchor.Element(Xdr + "from")), Corner(anchor.Element(Xdr + "to")), (string?)properties?.Attribute("name"),
                            target is null ? null : Picture(drawing, target, text), string.IsNullOrWhiteSpace(text) ? null : text));
                    }
            }
            catch (Exception e) when (e is FoliraException or InvalidDataException or XmlException) { }
        return found;
    }

    static string? Corner(XElement? marker)
        => Index(marker?.Element(Xdr + "col")?.Value) is < 16384 and int column && Index(marker?.Element(Xdr + "row")?.Value) is < SheetRows and int row ? Column(column + 1) + (row + 1) : null;

    // inspect detail=structures: pictures in cells, then floating ones.
    (List<object> Items, int InCells, int Floating) ImageStructures(SheetInfo sheet, int max, CancellationToken ct)
    {
        var items = new List<object>();
        int inCells = 0;
        foreach (var row in Rows(sheet.Name, ct))
            foreach (var cell in row.Cells)
                if (cell.Image is { } image && ++inCells <= max)
                    items.Add(ImageItem(sheet, "cell", image, cell.Address, null, null, null, sheet.Part + "#" + cell.Address));
        var floating = FloatingImages(sheet);
        foreach (var picture in floating.Take(Math.Max(0, max - inCells)))
            items.Add(ImageItem(sheet, "floating", picture.Image, picture.From, picture.To, picture.Name, picture.AltText, picture.Drawing));
        return (items, inCells, floating.Count);
    }

    static Dictionary<string, object?> ImageItem(SheetInfo sheet, string placement, CellImage? image, string? cell, string? to, string? name, string? altText, string locator)
    {
        var item = new Dictionary<string, object?> { ["sheet"] = sheet.Name, ["structure"] = "image", ["placement"] = placement };
        if (cell is not null) item["cell"] = cell;
        if (to is not null && to != cell) item["to"] = to;
        AddText(item, "name", name);
        AddText(item, "altText", image?.AltText ?? altText);
        if (image is not null)
        {
            item["image"] = image.Part;
            item["bytes"] = image.Bytes;
        }
        else
        {
            item["supported"] = false;
            item["reason"] = "linked or missing image; never fetched";
        }
        item["locator"] = locator;
        return item;
    }

    /// <summary>The original bytes of an image that a cell or a drawing of this workbook uses.</summary>
    public (byte[] Bytes, string Mime) ReadImage(string part)
    {
        if (string.IsNullOrWhiteSpace(part) || part.Length > 256)
            throw new InputException("image is not an image name returned by read or inspect.");
        _ = ImageOf("1");
        if (!(cellImages ?? []).Any(i => i?.Part == part) && !Sheets.Any(s => FloatingImages(s).Any(i => i.Image?.Part == part)))
            throw new InputException("No cell or drawing of this workbook uses that image.",
                "Pass the image value of a cell from read (such as xl/media/image1.png) or of an item from inspect detail=structures.");
        return EmbeddedImages.Read(zip, part);
    }
}
