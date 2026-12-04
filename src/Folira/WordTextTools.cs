using System.ComponentModel.DataAnnotations;
using System.ComponentModel;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// replace_word_text and fill_word_template: in-place text edits built on WordTextSplice.
// Both use the Word editing package policy and publication rules of edit_word.
public static partial class PackageWriter
{
    internal const int MaxTextMatches = 10000;
    internal const int MaxListedMatches = 200;

    static FoliraException TextInput(string message)
        => new("invalid_input", message, "Correct the structured request; no output was published.");

    static void PlainText(string? value, string name, int max, bool allowEmpty)
    {
        if (value is null || !allowEmpty && value.Length == 0 || value.Length > max)
            throw TextInput($"{name} must be {(allowEmpty ? 0 : 1)}..{max} characters.");
        if (value.Any(c => c < 32 && c is not ('\t' or '\n')))
            throw TextInput($"{name} may contain tab and line break (\\n) but no other control characters.");
    }

    /// <summary>
    /// Loads a Word package, collects paragraphs of the body (optionally headers and footers),
    /// lets <paramref name="plan"/> choose replacements, splices them and saves the output.
    /// </summary>
    static object WordTextEdit(string source, string output, bool headersAndFooters, bool controls, string? fromLocator, string? toLocator,
        Func<List<WordTextSplice.Paragraph>, (List<(WordTextSplice.Match Match, string Text)> Replacements, object Report)> plan)
    {
        var parts = WordPackage(source);
        var doc = Get(parts, "word/document.xml");
        var rels = parts.ContainsKey("word/_rels/document.xml.rels") ? Get(parts, "word/_rels/document.xml.rels") : Doc(E(P, "Relationships"));
        ValidateWordDocument(parts, doc, rels);
        var body = doc.Root!.Element(W + "body")!;
        var paragraphs = WordTextSplice.Paragraphs(body.Elements().Where(e => e.Name != W + "sectPr"), WordReader.BodyPrefix, "body", body, controls: controls).ToList();
        if (fromLocator is not null || toLocator is not null)
        {
            int Position(string locator, bool last)
            {
                bool Inside(WordTextSplice.Paragraph p) => p.Locator == locator || p.Locator.StartsWith(locator + "/", StringComparison.Ordinal);
                int at = last ? paragraphs.FindLastIndex(p => Inside(p)) : paragraphs.FindIndex(p => Inside(p));
                return at >= 0 ? at : throw TextInput($"Locator {locator} names no paragraph of this revision; use a read_word body locator.");
            }
            int from = fromLocator is null ? 0 : Position(fromLocator, false), to = toLocator is null ? paragraphs.Count - 1 : Position(toLocator, true);
            if (from > to)
                throw TextInput("fromLocator must not come after toLocator.");
            paragraphs = paragraphs.GetRange(from, to - from + 1);
        }
        var stories = new Dictionary<string, XDocument>(StringComparer.Ordinal);
        if (headersAndFooters)
            foreach (var rel in rels.Root!.Elements().Where(r => (string?)r.Attribute("Type") is { } type && (type == Relationship + "header" || type == Relationship + "footer")))
            {
                string part = ReadingPackage.Resolve("word/document.xml", rel);
                if (stories.ContainsKey(part) || !parts.ContainsKey(part))
                    continue;
                var story = stories[part] = Get(parts, part);
                string area = ((string)rel.Attribute("Type")!).EndsWith("/header", StringComparison.Ordinal) ? "header" : "footer";
                paragraphs.AddRange(WordTextSplice.Paragraphs(story.Root!.Elements(), part + "#block/", area, story.Root, controls: controls));
            }
        var (replacements, report) = plan(paragraphs);
        WordTextSplice.Apply(replacements);
        foreach (var paragraph in replacements.Select(r => r.Match.Paragraph).Distinct())
            if (WordTextSplice.TextLength(paragraph.Element, paragraph.Story) > 64000)
                throw new FoliraException("item_limit", $"{paragraph.Locator} would exceed 64000 characters of text; nothing was published.", "Use a shorter replacement.");
        var changed = replacements.Select(r => r.Match.Paragraph.Story).ToHashSet();
        if (changed.Contains(body))
            PutExact(parts, "word/document.xml", doc);
        foreach (var (part, story) in stories)
            if (changed.Contains(story.Root!))
                PutExact(parts, part, story);
        Save(output, parts);
        return report;
    }

    static IEnumerable<(int, int)> Occurrences(string text, string find, StringComparison comparison)
    {
        for (int at = text.IndexOf(find, comparison); at >= 0; at = text.IndexOf(find, at + find.Length, comparison))
            yield return (at, find.Length);
    }

    static object Listed(WordTextSplice.Match m) => new { locator = m.Paragraph.Locator, area = m.Paragraph.Area, offset = m.Offset, length = m.Length, text = m.Text };

    static object Skipped(WordTextSplice.Match m) => new { locator = m.Paragraph.Locator, area = m.Paragraph.Area, offset = m.Offset, text = m.Text, reason = m.Problem };

    static string At(WordTextSplice.Match m) => $"{m.Paragraph.Locator} offset {m.Offset}";

    // Offsets of each replacement in the output paragraph text, given the replacement lengths.
    static object[] Replaced(List<(WordTextSplice.Match Match, string Text)> chosen)
        => chosen.Take(MaxListedMatches).Select(r =>
        {
            int shift = chosen.Where(o => o.Match.Paragraph == r.Match.Paragraph && o.Match.Offset < r.Match.Offset).Sum(o => o.Text.Length - o.Match.Length);
            return (object)new { locator = r.Match.Paragraph.Locator, area = r.Match.Paragraph.Area, offset = r.Match.Offset, length = r.Match.Length, text = r.Match.Text, outputOffset = r.Match.Offset + shift, outputLength = r.Text.Length };
        }).ToArray();

    public static object ReplaceWordText(string source, string output, string find, string replace, string match, string mode, int? expectedCount, string? fromLocator, string? toLocator, string scope)
    {
        PlainText(find, "find", WordReader.MaxQueryLength, false);
        PlainText(replace, "replace", 64000, true);
        if (match is not ("exact" or "ignoreCase") || mode is not ("all" or "first") || scope is not ("body" or "all"))
            throw TextInput("match must be exact or ignoreCase, mode all or first, scope body or all.");
        if (expectedCount is < 1 or > MaxTextMatches)
            throw TextInput($"expectedCount must be 1..{MaxTextMatches}.");
        if (scope == "all" && (fromLocator is not null || toLocator is not null))
            throw TextInput("fromLocator/toLocator select main-body paragraphs; use scope body with them.");
        var comparison = match == "ignoreCase" ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        return WordTextEdit(source, output, scope == "all", false, fromLocator, toLocator, paragraphs =>
        {
            var matches = WordTextSplice.Find(paragraphs, text => Occurrences(text, find, comparison), MaxTextMatches);
            var unsafeMatches = matches.Where(m => m.Problem is not null).ToList();
            if (matches.Count == 0)
                throw new FoliraException("no_match", "The text was not found in the selected scope; nothing was published.", "Check the text with find_word_text.");
            if (expectedCount is not null && matches.Count != expectedCount)
                throw new FoliraException("match_count_mismatch", $"Found {matches.Count} matches ({unsafeMatches.Count} not safely replaceable), expected {expectedCount}; nothing was published.", "Inspect the matches with find_word_text, then adjust the text, scope or expectedCount.");
            if (mode == "first" && matches[0].Problem is { } problem)
                throw new FoliraException("unsafe_match", $"The first match ({At(matches[0])}) cannot be replaced in place: {problem}.", "Edit that paragraph in Word or narrow the scope.");
            var chosen = (mode == "first" ? matches.Take(1) : matches.Where(m => m.Problem is null)).Select(m => (m, replace)).ToList();
            if (chosen.Count == 0)
                throw new FoliraException("no_replaceable_match", $"None of the {matches.Count} matches can be replaced in place; first: {At(unsafeMatches[0])}: {unsafeMatches[0].Problem}.", "Edit those paragraphs in Word or use edit_word on the blocks.");
            var skipped = mode == "first" ? [] : unsafeMatches;
            return (chosen, new
            {
                matching = match == "ignoreCase" ? "ordinal case-insensitive within one paragraph's extracted text" : "exact ordinal within one paragraph's extracted text",
                matchCount = matches.Count,
                replacedCount = chosen.Count,
                skippedCount = skipped.Count,
                notSelectedCount = matches.Count - chosen.Count - skipped.Count,
                listTruncated = chosen.Count > MaxListedMatches || skipped.Count > MaxListedMatches,
                replacements = Replaced(chosen),
                skipped = skipped.Take(MaxListedMatches).Select(Skipped).ToArray(),
                semantics = "locators and offsets address the source revision; block structure is unchanged, so locators also hold in the output; outputOffset is the position in the output paragraph text",
            });
        });
    }

    static readonly Regex Placeholder = new(@"\{\{\s*([A-Za-z_][A-Za-z0-9_.-]{0,63})\s*\}\}", RegexOptions.CultureInvariant);

    public static object FillWordTemplate(string source, string output, Dictionary<string, string> values, bool allowUnresolved)
    {
        if (values is null || values.Count is < 1 or > 500)
            throw TextInput("values must hold 1..500 placeholder keys.");
        long characters = 0;
        foreach (var (key, value) in values)
        {
            if (!Regex.IsMatch(key, @"^[A-Za-z_][A-Za-z0-9_.-]{0,63}$"))
                throw TextInput($"Placeholder key '{key[..Math.Min(key.Length, 64)]}' must start with a letter or underscore and use letters, digits, _ . - (at most 64 characters).");
            PlainText(value, "Value of " + key, 64000, true);
            characters += value.Length;
        }
        if (characters > 1_000_000)
            throw TextInput("Values may total at most 1,000,000 characters.");
        // Placeholders inside block-level content controls are found so they are reported, never filled.
        return WordTextEdit(source, output, true, true, null, null, paragraphs =>
        {
            var keys = new List<string>();
            var matches = WordTextSplice.Find(paragraphs, text => Placeholder.Matches(text).Select(m =>
            {
                keys.Add(m.Groups[1].Value);
                return (m.Index, m.Length);
            }), MaxTextMatches);
            var found = matches.Select((m, i) => (Match: m, Key: keys[i])).ToList();
            var chosen = found.Where(f => f.Match.Problem is null && values.ContainsKey(f.Key)).Select(f => (f.Match, values[f.Key])).ToList();
            var missing = found.Where(f => !values.ContainsKey(f.Key)).GroupBy(f => f.Key, StringComparer.Ordinal)
                .Select(g => new { key = g.Key, count = g.Count(), locators = g.Select(f => f.Match.Paragraph.Locator).Distinct().Take(20).ToArray() }).ToArray();
            var skipped = found.Where(f => f.Match.Problem is not null && values.ContainsKey(f.Key)).ToList();
            var unused = values.Keys.Where(k => !found.Any(f => f.Key == k)).Order(StringComparer.Ordinal).ToArray();
            if (!allowUnresolved && (missing.Length > 0 || skipped.Count > 0))
                throw new FoliraException("unresolved_placeholders",
                    "Placeholders would remain: " + string.Join("; ", missing.Take(20).Select(m => $"{{{{{m.key}}}}} has no value ({m.count}x, first at {m.locators[0]})")
                        .Concat(skipped.Take(20).Select(s => $"{{{{{s.Key}}}}} at {At(s.Match)} cannot be replaced in place: {s.Match.Problem}"))) + ". Nothing was published.",
                    "Supply the missing values, fix the placeholders in Word, or set allowUnresolved=true.");
            return (chosen, new
            {
                placeholderSyntax = "{{key}}, key = letter or _ then letters, digits, _ . - (spaces inside the braces allowed)",
                found = found.Count,
                replacedCount = chosen.Count,
                keys = found.Where(f => values.ContainsKey(f.Key)).GroupBy(f => f.Key, StringComparer.Ordinal).Select(g => new { key = g.Key, count = g.Count(), replaced = g.Count(f => f.Match.Problem is null) }).ToArray(),
                missing,
                unused,
                skipped = skipped.Take(MaxListedMatches).Select(s => Skipped(s.Match)).ToArray(),
                listTruncated = chosen.Count > MaxListedMatches || skipped.Count > MaxListedMatches,
                replacements = Replaced(chosen),
                scope = "main body including table cells, headers and footers; footnotes, endnotes, comments, text boxes and content controls are not filled",
            });
        });
    }
}

public partial class Tools
{
    static JsonObject WithReport(object written, string name, object? report)
    {
        var node = JsonSerializer.SerializeToNode(written)!.AsObject();
        node[name] = JsonSerializer.SerializeToNode(report);
        return node;
    }

    [McpServerTool(Name = "replace_word_text", Title = "Replace Word text",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Replace text in DOCX paragraphs in place: paragraph and other runs keep their formatting; new text takes the formatting of the run where the match starts. match exact|ignoreCase, mode all|first, expectedCount refuses any other count, from/toLocator bound the body, scope body|all (+headers/footers). Unsafe matches are listed, not changed.")]
    public Task<CallToolResult> ReplaceWordText(string path, string outputPath, string expectedRevision, string find, string replace, [WordTextMatches] string match = "exact", [AllowedValues("all", "first")] string mode = "all", int? expectedCount = null, string? fromLocator = null, string? toLocator = null, [WordScopes] string scope = "body", bool overwrite = false, CancellationToken cancellationToken = default)
        => WriteGuard(async () =>
        {
            object? report = null;
            var written = await Writes.Write(outputPath, ".docx", path, expectedRevision, overwrite, cancellationToken, (source, output) =>
            {
                report = PackageWriter.ReplaceWordText(source!, output, find, replace, match, mode, expectedCount, fromLocator, toLocator, scope);
                return Task.CompletedTask;
            });
            return (object)WithReport(written, "replacement", report);
        });

    [McpServerTool(Name = "fill_word_template", Title = "Fill Word template",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Fill {{key}} placeholders in a DOCX body, table cells, headers and footers from values {key: text} (\\n = line break), in place like replace_word_text. Reports placeholders without values, unused keys and unsafe positions; these refuse unless allowUnresolved=true. Plain text only; nothing is fetched or evaluated.")]
    public Task<CallToolResult> FillWordTemplate(string path, string outputPath, string expectedRevision, Dictionary<string, string> values, bool allowUnresolved = false, bool overwrite = false, CancellationToken cancellationToken = default)
        => WriteGuard(async () =>
        {
            object? report = null;
            var written = await Writes.Write(outputPath, ".docx", path, expectedRevision, overwrite, cancellationToken, (source, output) =>
            {
                report = PackageWriter.FillWordTemplate(source!, output, values, allowUnresolved);
                return Task.CompletedTask;
            });
            return (object)WithReport(written, "fill", report);
        });
}
