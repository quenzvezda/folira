using System.ComponentModel;
using ModelContextProtocol;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using static Folira.ReadingPackage;

namespace Folira;

/// <summary>Counts reported with a Markdown export so an agent can tell what the text holds.</summary>
public sealed class MarkdownSummary
{
    public int Blocks { get; set; }
    public int Headings { get; set; }
    public int Paragraphs { get; set; }
    public int ListItems { get; set; }
    public int Tables { get; set; }
    public int TableRows { get; set; }
    public int MergedCells { get; set; }
    public int NestedTables { get; set; }
    public int Images { get; set; }
    public int LinkedImages { get; set; }
    public int EmptyParagraphsSkipped { get; set; }
    public int UnsupportedBlocks { get; set; }
    /// <summary>Embedded HTML pages or Word documents whose content is in the text (altChunk).</summary>
    public int ImportedParts { get; set; }
    public int TrackedChanges { get; set; }
    public int StrikeRuns { get; set; }
    /// <summary>Highlighted pieces of text per stored colour name.</summary>
    public SortedDictionary<string, int> HighlightRuns { get; } = new(StringComparer.Ordinal);
}

// Main-body DOCX → Markdown for reading long documents with a fraction of read's bytes.
// Text follows read: deleted revision text and mc:Fallback duplicates are omitted,
// field results are kept and instructions dropped. Headings use outline levels; list items
// and numbered headings carry the label Word shows (WordNumbering.cs); tables become pipe
// tables whose merged-away cells are left empty; images are referenced by relationship ID.
public sealed partial class WordReader
{
    static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    internal const int MaxMarkdownCharacters = 32_000_000;

    public string Markdown(MarkdownSummary summary, CancellationToken ct)
    {
        var body = document.Root?.Element(W + "body") ?? throw new InvalidDataException("Word body missing");
        var md = new StringBuilder();
        foreach (var node in body.Elements().Where(n => n.Name != W + "sectPr"))
        {
            ct.ThrowIfCancellationRequested();
            summary.Blocks++;
            if (IsImport(node) && Imported(node, summary.Blocks, ct).Reader is { } imported)
            {
                summary.ImportedParts++;
                lastWasList = false;
                foreach (var child in imported.BodyElements())
                {
                    ct.ThrowIfCancellationRequested();
                    imported.BodyMarkdown(child, md, summary, ct);
                    MarkdownBound(md);
                }
                continue;
            }
            BodyMarkdown(node, md, summary, ct);
            MarkdownBound(md);
        }
        summary.TrackedChanges = body.Descendants().Count(e => e.Name == W + "ins" || e.Name == W + "del" || e.Name == W + "moveFrom" || e.Name == W + "moveTo");
        return md.ToString().TrimEnd() + "\n";
    }

    static void MarkdownBound(StringBuilder md)
    {
        if (md.Length > MaxMarkdownCharacters)
            throw new FoliraException("output_limit", "The Markdown text exceeds 32 million characters.", "Read the document in block ranges with read instead.");
    }

    void BodyMarkdown(XElement node, StringBuilder md, MarkdownSummary summary, CancellationToken ct)
    {
        if (node.Name == W + "p")
        {
            var (text, list) = ParagraphMarkdown(node, summary, cell: false);
            if (text is null) { summary.EmptyParagraphsSkipped++; return; }
            // Consecutive list items stay one list; everything else is a separate block.
            if (list && md.Length > 0 && lastWasList) md.Length -= 1;
            md.Append(text).Append("\n\n");
            lastWasList = list;
            return;
        }
        lastWasList = false;
        if (node.Name == W + "tbl")
            TableMarkdown(node, md, summary);
        else if (node.Name == W + "sdt" || node.Name == W + "customXml")
        {
            var content = node.Name == W + "sdt" ? node.Element(W + "sdtContent") : node;
            foreach (var child in content?.Elements().Where(e => e.Name != W + "sdtPr" && e.Name != W + "sdtEndPr" && e.Name != W + "customXmlPr") ?? [])
            {
                ct.ThrowIfCancellationRequested();
                BodyMarkdown(child, md, summary, ct);
            }
        }
        else if (node.Name.LocalName is not ("bookmarkStart" or "bookmarkEnd" or "proofErr" or "permStart" or "permEnd"))
        {
            summary.UnsupportedBlocks++;
            md.Append("<!-- unsupported block: ").Append(node.Name.LocalName).Append(" -->\n\n");
        }
    }
    bool lastWasList;

    // Null text when the paragraph has nothing to show. list = rendered as a list item.
    (string? Text, bool List) ParagraphMarkdown(XElement paragraph, MarkdownSummary summary, bool cell)
    {
        var (outline, _) = Outline(paragraph);
        bool heading = outline is not null;
        string inline = Inline(paragraph, heading, summary).Replace('\f', '\n').Replace('\u000E', ' ');
        var images = new List<string>();
        foreach (var blip in paragraph.Descendants(A + "blip").Where(b => !b.Ancestors(WordMarkup.Mc + "Fallback").Any()))
        {
            var docPr = blip.Ancestors().FirstOrDefault(a => a.Name == Wp + "inline" || a.Name == Wp + "anchor")?.Element(Wp + "docPr");
            string alt = Escape(((string?)docPr?.Attribute("descr")).NullIfBlank() ?? ((string?)docPr?.Attribute("title")).NullIfBlank() ?? "image").Replace('\n', ' ').Replace("\r", "");
            if ((string?)blip.Attribute(R + "embed") is { } embed) { images.Add("![" + alt + "](" + idPrefix + embed + ")"); summary.Images++; }
            else { images.Add("[linked image, not fetched: " + alt + "]"); summary.LinkedImages++; }
        }
        if (inline.All(c => char.IsWhiteSpace(c) || c == '\u00A0') && images.Count == 0)
            return (null, false);
        string text = images.Count == 0 ? inline : inline.TrimEnd() + (inline.Trim().Length == 0 ? "" : " ") + string.Join(" ", images);
        var lines = text.Split('\n').Select(l => l.Trim(' ', '\t', '\u00A0')).Where(l => l.Length > 0).ToArray();
        var list = ListItem(paragraph);
        string label = Escape(list?.Label ?? "");
        if (heading)
        {
            summary.Headings++;
            string headingText = (label.Length > 0 ? label + " " : "") + string.Join(" ", lines);
            return cell ? (Cell("**" + headingText + "**"), false) : (new string('#', Math.Clamp(outline!.Value + 1, 1, 6)) + " " + headingText, false);
        }
        string marker = "";
        if (list is not null)
        {
            // A label Markdown does not read as a list marker (a., 1.1, (1)) follows a bullet.
            marker = list.Format == "bullet" ? "- " : label.Length == 0 ? "" : cell || ListMarker.IsMatch(label) ? label + " " : "- " + label + " ";
            if (!cell && marker.Length > 0) marker = new string(' ', 2 * (list.Level - 1)) + marker;
            summary.ListItems++;
        }
        else summary.Paragraphs++;
        if (cell) return (Cell(marker + string.Join("\n", lines)), marker.Length > 0);
        // Continuation lines align with the item's text, after its list marker.
        string indent = new(' ', marker.Length == 0 ? 0 : marker.IndexOf(' ', 2 * (list!.Level - 1)) + 1);
        var result = new StringBuilder(marker);
        for (int i = 0; i < lines.Length; i++)
            result.Append(i == 0 ? "" : "\n" + indent).Append(LineStart(lines[i]));
        return (result.ToString(), marker.Length > 0);
    }

    static string Cell(string text) => text.Replace("|", "\\|").Replace("\n", "<br>");

    static readonly Regex ListMarker = new(@"^\d{1,9}[.)]$", RegexOptions.CultureInvariant);

    // The formatting Markdown shows. Headings keep only strikethrough and highlight, which say
    // something about the text; bold and italic there are decoration.
    sealed record Emphasis(bool Bold, bool Italic, bool Strike, string? Highlight, string? Link);

    static Emphasis EmphasisOf(Dictionary<string, object> run, bool plain) => new(
        !plain && run.ContainsKey("bold"), !plain && run.ContainsKey("italic"), run.ContainsKey("strike"),
        run.GetValueOrDefault("highlight") as string, plain ? null : (run.GetValueOrDefault("hyperlink") as string).NullIfBlank());

    // Inline text with bold/italic, strikethrough, highlight and external hyperlinks. Neighbouring
    // runs that differ only in formatting Markdown does not show are one piece.
    string Inline(XElement paragraph, bool plain, MarkdownSummary summary)
    {
        var pieces = new List<(string Text, Emphasis Emphasis)>();
        foreach (var run in Runs(paragraph))
        {
            var emphasis = EmphasisOf(run, plain);
            if (pieces.Count > 0 && pieces[^1].Emphasis == emphasis)
                pieces[^1] = (pieces[^1].Text + (string)run["text"], emphasis);
            else
                pieces.Add(((string)run["text"], emphasis));
        }
        var text = new StringBuilder();
        foreach (var (raw, (bold, italic, strike, highlight, url)) in pieces)
        {
            string value = Escape(raw);
            string mark = bold && italic ? "***" : bold ? "**" : italic ? "*" : "";
            string core = value.Trim(' ', '\t', '\n', '\u00A0');
            if (core.Length > 0)
            {
                int lead = value.IndexOf(core, StringComparison.Ordinal);
                string before = value[..lead], after = value[(lead + core.Length)..];
                if (mark.Length > 0) core = mark + core + mark;
                if (strike)
                {
                    core = "~~" + core + "~~";
                    summary.StrikeRuns++;
                }
                if (highlight is not null)
                {
                    core = "<mark class=\"" + new string(highlight.Where(char.IsAsciiLetterOrDigit).ToArray()) + "\">" + core + "</mark>";
                    summary.HighlightRuns[highlight] = summary.HighlightRuns.GetValueOrDefault(highlight) + 1;
                }
                if (url is not null)
                    core = "[" + core + "](" + url.Replace(" ", "%20").Replace("(", "%28").Replace(")", "%29").Replace("<", "%3C").Replace(">", "%3E") + ")";
                value = before + core + after;
            }
            text.Append(value);
        }
        return text.ToString();
    }

    // Backslash-escape characters that would otherwise start Markdown syntax inside text.
    // Underscores inside words (user_id) are left alone; they never start emphasis there.
    static string Escape(string text)
    {
        var result = new StringBuilder(text.Length + 8);
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c is '\\' or '`' or '*' or '[' or ']' or '<' || c == '~' && (i > 0 && text[i - 1] == '~' || i + 1 < text.Length && text[i + 1] == '~'))
                result.Append('\\');
            else if (c == '_' && !(i > 0 && char.IsLetterOrDigit(text[i - 1]) && i + 1 < text.Length && char.IsLetterOrDigit(text[i + 1])))
                result.Append('\\');
            result.Append(c);
        }
        return result.ToString();
    }

    static readonly Regex BlockStart = new(@"^(#{1,6}(?=\s|$)|>|[-+=](?=\s|$)|\d{1,9}(?=[.)](\s|$)))", RegexOptions.CultureInvariant);
    // A line of paragraph text that would read as a heading, quote, list or rule is escaped.
    static string LineStart(string line)
    {
        var match = BlockStart.Match(line);
        if (!match.Success) return line;
        return char.IsDigit(line[0]) ? line[..match.Length] + "\\" + line[match.Length..] : "\\" + line;
    }

    void TableMarkdown(XElement table, StringBuilder md, MarkdownSummary summary)
    {
        var rows = TableCells(table, summary, 0);
        summary.Tables++;
        if (rows.Count == 0) { md.Append("<!-- empty table -->\n\n"); return; }
        int width = Math.Max(1, rows.Max(r => r.Count));
        foreach (var row in rows) while (row.Count < width) row.Add("");
        void Row(List<string> cells) => md.Append("| ").Append(string.Join(" | ", cells)).Append(" |\n");
        Row(rows[0]);
        md.Append('|').Append(string.Concat(Enumerable.Repeat("---|", width))).Append('\n');
        foreach (var row in rows.Skip(1)) Row(row);
        md.Append('\n');
    }

    // Cell texts per row on the table grid: gridBefore/gridAfter and spanned columns become
    // empty cells, and vertically merged continuation cells are empty.
    List<List<string>> TableCells(XElement table, MarkdownSummary summary, int depth)
    {
        if (depth > 8) throw Unsupported("Nested Word table depth exceeds 8.");
        var rows = new List<List<string>>();
        int cells = 0;
        foreach (var tr in table.Elements(W + "tr"))
        {
            if (rows.Count >= 1000) throw Unsupported("A Word table exceeds 1000 rows.");
            var row = new List<string>();
            var trPr = tr.Element(W + "trPr");
            row.AddRange(Enumerable.Repeat("", Math.Clamp((int?)trPr?.Element(W + "gridBefore")?.Attribute(W + "val") ?? 0, 0, 64)));
            foreach (var tc in tr.Elements(W + "tc"))
            {
                if (++cells > 10000) throw Unsupported("A Word table exceeds 10000 cells.");
                var tcPr = tc.Element(W + "tcPr");
                int span = Math.Clamp((int?)tcPr?.Element(W + "gridSpan")?.Attribute(W + "val") ?? 1, 1, 64);
                bool continued = tcPr?.Element(W + "vMerge") is { } merge && (string?)merge.Attribute(W + "val") is null or "continue";
                if (span > 1 || continued) summary.MergedCells++;
                row.Add(continued ? "" : CellMarkdown(tc, summary, depth));
                row.AddRange(Enumerable.Repeat("", span - 1));
            }
            row.AddRange(Enumerable.Repeat("", Math.Clamp((int?)trPr?.Element(W + "gridAfter")?.Attribute(W + "val") ?? 0, 0, 64)));
            rows.Add(row);
            summary.TableRows++;
        }
        return rows;
    }

    string CellMarkdown(XElement container, MarkdownSummary summary, int depth)
    {
        var parts = new List<string>();
        foreach (var node in container.Elements())
        {
            if (node.Name == W + "p")
            {
                if (ParagraphMarkdown(node, summary, cell: true).Text is { } text) parts.Add(text);
            }
            else if (node.Name == W + "tbl")
            {
                summary.NestedTables++;
                // A pipe table cannot hold a table: nested rows become lines of "a ; b" cells.
                parts.AddRange(TableCells(node, summary, depth + 1).Select(r => string.Join(" ; ", r.Where(c => c.Length > 0))).Where(r => r.Length > 0));
            }
            else if (node.Name == W + "sdt")
            {
                if (node.Element(W + "sdtContent") is { } content && CellMarkdown(content, summary, depth) is { Length: > 0 } inner) parts.Add(inner);
            }
            else if (node.Name == W + "customXml")
            {
                if (CellMarkdown(node, summary, depth) is { Length: > 0 } inner) parts.Add(inner);
            }
            else if (node.Name.LocalName is not ("tcPr" or "bookmarkStart" or "bookmarkEnd" or "proofErr" or "permStart" or "permEnd" or "customXmlPr"))
                parts.Add("[unsupported " + node.Name.LocalName + "]");
        }
        return string.Join("<br>", parts);
    }
}

static class MarkdownText
{
    public static string? NullIfBlank(this string? text) => string.IsNullOrWhiteSpace(text) ? null : text;
}

public partial class Tools
{
    [McpServerTool(Name = "export_word_markdown", Title = "Export Word as Markdown",
        ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Write a Word (.docx/.docm/.doc) main body as Markdown to a new .md at an absent outputPath: headings and list items with "
        + "their numbers, bold/italic/strike, highlight, links, pipe tables (merged cells empty), images as relationship IDs for read_word_image. "
        + "Returns path, revision and counts, not the text; read the file to use it. Never overwrites.")]
    // A .doc source is converted through Office first, as for the read tools (RouteAsync).
    public Task<CallToolResult> ExportWordMarkdown(string path, string outputPath, string? expectedRevision = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            MarkdownDestination(outputPath).Parent.Dispose();
            if (FormatOf(path, ".docx, .docm and .doc") != ReadFormat.Word)
                throw new InputException($"export_word_markdown exports Word documents (.docx, .docm, .doc), not {ReadFormats.Describe(ReadFormat.Workbook, path)}.");
            return () => Guard(() => ExportMarkdown(path, outputPath, expectedRevision, cancellationToken));
        });

    (string Path, PathGuard Parent) MarkdownDestination(string outputPath)
    {
        string destination = policy.Authorize(outputPath);
        if (!Path.GetExtension(destination).Equals(".md", StringComparison.OrdinalIgnoreCase))
            throw new InputException("outputPath must end in .md.");
        var parent = PathGuard.Open(Path.GetDirectoryName(destination)!, true);
        if (File.Exists(destination) || Directory.Exists(destination))
        {
            parent.Dispose();
            throw new FoliraException("output_exists", "Markdown output already exists; export never overwrites a file.", "Choose a new outputPath.");
        }
        return (destination, parent);
    }

    object ExportMarkdown(string path, string outputPath, string? expectedRevision, CancellationToken ct)
    {
        var (destination, parent) = MarkdownDestination(outputPath);
        using var parentGuard = parent;
        using var source = OpenRead(path, expectedRevision);
        var summary = new MarkdownSummary();
        string markdown;
        using (var word = new WordReader(source.ContentPath)) markdown = word.Markdown(summary, ct);
        source.Verify();
        byte[] bytes = new UTF8Encoding(false).GetBytes(markdown);
        using var stage = new ArtifactLease(policy, Path.GetDirectoryName(destination));
        string staged = Path.Combine(stage.DirectoryPath, "export.md");
        using (var stream = new FileStream(staged, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { stream.Write(bytes); stream.Flush(true); }
        ct.ThrowIfCancellationRequested();
        File.Move(staged, destination, false);
        return new
        {
            source = SourceOf(source),
            output = new { path = destination, revision = "sha256:" + Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant(), mimeType = "text/markdown; charset=utf-8", bytes = bytes.Length, characters = markdown.Length },
            summary = new { blocks = summary.Blocks, headings = summary.Headings, paragraphs = summary.Paragraphs, listItems = summary.ListItems, tables = summary.Tables, tableRows = summary.TableRows, mergedCells = summary.MergedCells, nestedTables = summary.NestedTables, images = summary.Images, linkedImages = summary.LinkedImages, emptyParagraphsSkipped = summary.EmptyParagraphsSkipped, unsupportedBlocks = summary.UnsupportedBlocks, importedParts = summary.ImportedParts, trackedChanges = summary.TrackedChanges, strikeRuns = summary.StrikeRuns, highlightRuns = summary.HighlightRuns }
        };
    }
}
