using System.IO.Compression;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Links to other workbooks when a range is rendered. The values a link last read are stored in
// the workbook itself, so rendering needs no other file. The private snapshot that Excel opens
// has its link targets replaced: whatever Excel does with a link, no path or address of the
// original is left to contact, and a relative one cannot resolve against the snapshot's folder.
// DDE and OLE links start programs and stay refused, as does every other external relationship.
static class WorkbookLinks
{
    internal const string Folder = "xl/externalLinks/", RelationshipFolder = "xl/externalLinks/_rels/";
    internal const string Method = "links to other workbooks detached, their last saved values shown";

    static bool Under(ZipArchiveEntry entry, string folder, string extension)
        => entry.FullName.StartsWith(folder, StringComparison.OrdinalIgnoreCase) && entry.FullName.EndsWith(extension, StringComparison.OrdinalIgnoreCase);

    internal static bool IsPath(string relationshipsPart, XElement relation)
        => relationshipsPart.StartsWith(RelationshipFolder, StringComparison.OrdinalIgnoreCase)
            && (string?)relation.Attribute("Type") is { } type
            && type[(type.LastIndexOf('/') + 1)..] is "externalLinkPath" or "externalLinkLongPath" or "xlPathMissing" or "xlStartup" or "xlAlternateStartup" or "xlLibrary";

    internal static bool IsWorkbookLink(XElement? root)
        => root?.Name == S + "externalLink" && root.Element(S + "externalBook") is not null && !root.Descendants().Any(e => e.Name.LocalName is "ddeLink" or "oleLink");

    // Whether a formula reads a linked workbook: Excel stores such a reference as [n]Sheet!A1.
    internal static bool InFormula(string formula) => System.Text.RegularExpressions.Regex.IsMatch(formula, @"\[[0-9]+\]");

    /// <summary>Whether the package holds link parts, all of them plain links to workbooks.</summary>
    internal static bool Check(ZipArchive zip)
    {
        var entries = zip.Entries.Where(e => e.FullName.StartsWith(Folder, StringComparison.OrdinalIgnoreCase)).ToArray();
        foreach (var entry in entries)
        {
            if (Under(entry, RelationshipFolder, ".rels"))
                continue; // its targets are checked with every other relationship part
            var root = Under(entry, Folder, ".xml") ? Load(zip, entry.FullName).Root : null;
            if (!IsWorkbookLink(root))
                throw new FoliraException("unsupported_native_content", "Native rendering refuses DDE and OLE links and link parts it does not recognize.",
                    "Render a copy without these links. Values stored in the workbook can be read with read.");
        }
        return entries.Length > 0;
    }

    /// <summary>Points every workbook link of a private snapshot at a file name that does not exist.</summary>
    internal static void Detach(string snapshot)
    {
        using var zip = ZipFile.Open(snapshot, ZipArchiveMode.Update);
        int number = 0;
        foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith(Folder, StringComparison.OrdinalIgnoreCase)).ToArray())
        {
            XDocument xml;
            using (var stored = entry.Open()) using (var reader = Reader(stored)) xml = XDocument.Load(reader);
            if (Under(entry, RelationshipFolder, ".rels"))
                foreach (var relation in xml.Root!.Elements(P + "Relationship"))
                    relation.SetAttributeValue("Target", $"folira-detached-link-{++number}.xlsx");
            else
                // Microsoft 365 also stores the SharePoint address and item identity of a link.
                xml.Descendants().Where(e => e.Name.LocalName == "alternateUrls").Remove();
            string name = entry.FullName;
            entry.Delete();
            using var stream = zip.CreateEntry(name).Open();
            xml.Save(stream, SaveOptions.DisableFormatting);
        }
    }
}
