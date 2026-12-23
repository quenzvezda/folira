using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace Folira;

// What the first bytes of a file hold, whatever its extension says. Read tools ask this for
// .xls, .xlsb, .doc, .htm and .html: a compound file (binary Office, converted through Office),
// a ZIP package (OpenXML, read directly), HTML (read by HtmlConversion as a document), other
// text (XML Spreadsheet 2003, RTF, MHT, plain text: refused) or other binary content (refused).
internal enum ContentKind { Compound, Zip, Html, Text, Binary }

internal static class ContentSniff
{
    internal const int HeadBytes = 4096;

    public static ContentKind Of(ReadOnlySpan<byte> head, bool htmlName)
    {
        if (head.Length >= 8 && head[..8].SequenceEqual(LegacyContainer.CompoundSignature)) return ContentKind.Compound;
        if (head.Length >= 4 && head[0] == 0x50 && head[1] == 0x4b && head[2] == 0x03 && head[3] == 0x04) return ContentKind.Zip;
        if (Text(head) is not { } text) return ContentKind.Binary;
        // An .htm/.html name decides for any text; under an Office name only markup that starts
        // like an HTML page counts, so XML Spreadsheet 2003, RTF, MHT or CSV text is not HTML.
        return htmlName || LooksLikeHtml(text) ? ContentKind.Html : ContentKind.Text;
    }

    // The head as text: by its byte order mark, else bytes as Latin-1 (the markup that decides is
    // ASCII). NUL bytes without a UTF-16 byte order mark mean binary content.
    static string? Text(ReadOnlySpan<byte> head)
    {
        if (head.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF])) return Encoding.UTF8.GetString(head[3..]);
        if (head.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE])) return Encoding.Unicode.GetString(head[2..(2 + (head.Length - 2) / 2 * 2)]);
        if (head.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF])) return Encoding.BigEndianUnicode.GetString(head[2..(2 + (head.Length - 2) / 2 * 2)]);
        if (head.Contains((byte)0)) return null;
        return Encoding.Latin1.GetString(head);
    }

    static readonly string[] Starts = ["<!doctype html", "<html", "<head", "<body", "<table", "<meta"];

    // After whitespace, an XML declaration and comments, the first markup must be an HTML
    // doctype or an html, head, body, table or meta tag.
    internal static bool LooksLikeHtml(string text)
    {
        int at = 0;
        while (true)
        {
            while (at < text.Length && (char.IsWhiteSpace(text[at]) || text[at] == '﻿')) at++;
            if (at >= text.Length) return false;
            var rest = text.AsSpan(at);
            if (rest.StartsWith("<?xml", StringComparison.OrdinalIgnoreCase))
            {
                int end = rest.IndexOf("?>", StringComparison.Ordinal);
                if (end < 0) return false;
                at += end + 2;
                continue;
            }
            if (rest.StartsWith("<!--", StringComparison.Ordinal))
            {
                int end = rest.IndexOf("-->", StringComparison.Ordinal);
                if (end < 0) return false;
                at += end + 3;
                continue;
            }
            foreach (string start in Starts)
                if (rest.StartsWith(start, StringComparison.OrdinalIgnoreCase) && (rest.Length == start.Length || rest[start.Length] is ' ' or '\t' or '\r' or '\n' or '>' or '/'))
                    return true;
            return false;
        }
    }
}

// HTML (a web page, or a web application's export saved as .xls or .doc) converted, without
// Office, into an internal .docx snapshot that the Word readers read: a bounded, tolerant,
// static parser. Nothing runs and nothing referenced is fetched or opened: scripts, styles,
// links, frames, objects and every src or href stay text. The output depends on the source
// bytes only, so locators are stable for a revision. Two passes over the source: the first
// measures tables (grid width, rows, cells, nesting) and writes embedded data-URI images; the
// second streams word/document.xml with that knowledge, so no tree of the whole page is held.
// ConvertSheets reads the same page as a workbook instead: one worksheet per table (HtmlSheets).
internal static class HtmlConversion
{
    internal const int MaxDepth = 256;
    // Verification lowers MaxTags, MaxImageBytes and MaxDocumentBytes to reach them with small files.
    internal static long MaxTags = 10_000_000;
    internal const int MaxBodyBlocks = 1_000_000;
    internal const long MaxParagraphs = 3_000_000;
    internal const long MaxCells = 3_000_000;
    internal const int MaxColumns = 16_384;
    internal static long MaxImageBytes = 256_000_000;
    internal const int MaxImages = 10_000;
    internal const int MaxImageChars = 12_000_000;
    internal const int MaxTableDepth = 8;
    // The read limit of an XML part (ReadingPackage.Load).
    internal static long MaxDocumentBytes = 32_000_000;
    // Word tables are emitted in pieces of at most these rows, cells and estimated JSON bytes,
    // so every table block fits the read page limits (WordReader allows 1,000 rows/10,000 cells).
    internal const int ChunkRows = 50, ChunkCells = 250, ChunkJsonBytes = 64_000;
    // A paragraph longer than this is continued in the next one (the reader stops at 64,000).
    internal const int SplitCharacters = 32_000, MaxParagraphCharacters = 60_000, MaxParagraphImages = 32, MaxRuns = 2_000;
    // Conversions run by this process (verification observes that the cache serves repeats).
    internal static long Runs;

    // Sheets: the tables ConvertSheets writes as worksheets, in the same order and with the same size.
    internal sealed record Result(long DocumentBytes, int BodyBlocks, string Encoding, int Images, int Tables, IReadOnlyList<HtmlSheet> Sheets);

    // The worksheets of its tables are not one XML part, so they may still be readable.
    static FoliraException DocumentTooLarge() => Limit(FormattableString.Invariant($"converts to more than {MaxDocumentBytes} bytes of document XML (the reader's part limit)"),
        "Read its tables as sheets instead (inspect with detail=structures lists them), or open it in Word or Excel, save it as .docx or .xlsx and read that copy.");

    internal static FoliraException Limit(string what, string? action = null) => new("unsupported_structure",
        "The HTML file " + what + "; Folira does not read it partially.",
        action ?? "Open it in Word or Excel and save it as .docx or .xlsx, then read that copy.");

    public static Result Convert(Stream source, string output, CancellationToken ct, Action<string>? progress = null)
    {
        Interlocked.Increment(ref Runs);
        using var file = new FileStream(output, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
        var result = Convert(source, file, ct, progress);
        file.Flush(true);
        return result;
    }

    // file: an empty seekable stream, left open. An HTML part of a Word document is converted in memory.
    public static Result Convert(Stream source, Stream file, CancellationToken ct, Action<string>? progress = null)
    {
        var (encoding, skip, name) = DetectEncoding(source, ct);
        long documentBytes;
        Builder second;
        Package package;
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            package = new Package(zip);
            var stats = new List<TableStat>();
            Run(source, encoding, skip, new Builder(null, package, stats), ct, progress, 1);
            var entry = zip.CreateEntry("word/document.xml", CompressionLevel.Fastest);
            using (var counting = new CountingStream(entry.Open()))
            {
                using (var writer = new StreamWriter(counting, new UTF8Encoding(false), 1 << 16))
                {
                    second = new Builder(writer, package, stats);
                    writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                    writer.Write("<w:document xmlns:w=\"" + W + "\" xmlns=\"" + W + "\" xmlns:r=\"" + R + "\" xmlns:a=\"" + A + "\" xmlns:wp=\"" + Wp + "\"><body>");
                    Run(source, encoding, skip, second, ct, progress, 2);
                    writer.Write("</body></w:document>");
                }
                documentBytes = counting.Count;
            }
            if (documentBytes > MaxDocumentBytes) throw DocumentTooLarge();
            package.Finish();
        }
        return new(documentBytes, second.BodyBlocks, name, package.Embedded, second.Tables, second.Sheets);
    }

    // The page as a workbook snapshot: every outermost table that is not a layout wrapper is one
    // worksheet (HtmlSheets). Text outside the cells of these tables is not in it.
    public static IReadOnlyList<HtmlSheet> ConvertSheets(Stream source, string output, CancellationToken ct, Action<string>? progress = null)
    {
        Interlocked.Increment(ref Runs);
        var (encoding, skip, _) = DetectEncoding(source, ct);
        var stats = new List<TableStat>();
        Run(source, encoding, skip, new Builder(null, null, stats), ct, progress, 1);
        using var file = new FileStream(output, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
        Builder second;
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            using var sheets = new HtmlSheets(zip);
            second = new Builder(null, null, stats, sheets);
            Run(source, encoding, skip, second, ct, progress, 2);
            sheets.Finish(second.Sheets);
        }
        file.Flush(true);
        return second.Sheets;
    }

    static void Run(Stream source, Encoding encoding, long skip, Builder builder, CancellationToken ct, Action<string>? progress, int pass)
    {
        source.Position = skip;
        using var reader = new StreamReader(source, encoding, false, 1 << 16, leaveOpen: true);
        var lexer = new Lexer(reader);
        var clock = Stopwatch.StartNew();
        long tokens = 0;
        while (lexer.Next())
        {
            if ((++tokens & 0x3fff) == 0)
            {
                ct.ThrowIfCancellationRequested();
                if (progress is not null && clock.ElapsedMilliseconds >= 1000)
                {
                    clock.Restart();
                    progress(FormattableString.Invariant($"Reading the HTML file without Office, pass {pass} of 2: {source.Position / 1_000_000} of {source.Length / 1_000_000} MB"));
                }
            }
            switch (lexer.Type)
            {
                case Token.Text: builder.Text(lexer.Text); break;
                case Token.Start: builder.Start(lexer.Name, lexer.Attributes, lexer.SelfClosing, lexer.Truncated); break;
                case Token.End: builder.End(lexer.Name); break;
            }
        }
        ct.ThrowIfCancellationRequested();
        builder.Finish();
    }

    internal const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    internal const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    internal const string Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    // A byte order mark; else a charset declared in a meta element of the first 4 KB; else
    // strict UTF-8 when the whole file decodes as UTF-8, else Windows-1252.
    static (Encoding Encoding, long Skip, string Name) DetectEncoding(Stream source, CancellationToken ct)
    {
        source.Position = 0;
        byte[] head = new byte[ContentSniff.HeadBytes];
        int length = source.ReadAtLeast(head, head.Length, throwOnEndOfStream: false);
        var span = head.AsSpan(0, length);
        if (span.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF])) return (new UTF8Encoding(false, false), 3, "utf-8");
        if (span.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE])) return (new UnicodeEncoding(false, false, false), 2, "utf-16le");
        if (span.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF])) return (new UnicodeEncoding(true, false, false), 2, "utf-16be");
        var declared = Regex.Match(Encoding.Latin1.GetString(span), @"<meta\b[^>]*?charset\s*=\s*[""']?\s*([A-Za-z0-9._:\-]{1,40})", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        if (declared.Success && Named(declared.Groups[1].Value) is { } named) return (named.Encoding, 0, named.Name);
        var decoder = new UTF8Encoding(false, true).GetDecoder();
        byte[] buffer = new byte[1 << 20];
        try
        {
            source.Position = 0;
            int read;
            while ((read = source.Read(buffer, 0, buffer.Length)) > 0)
            {
                ct.ThrowIfCancellationRequested();
                decoder.GetCharCount(buffer, 0, read, false);
            }
            decoder.GetCharCount(buffer, 0, 0, true);
            return (new UTF8Encoding(false, false), 0, "utf-8");
        }
        catch (DecoderFallbackException) { return (Windows1252, 0, "windows-1252"); }
    }

    static Encoding Windows1252 => CodePagesEncodingProvider.Instance.GetEncoding(1252)!;

    // Charset labels as browsers treat them: Latin-1 and ASCII labels mean Windows-1252, and a
    // UTF-16 label without a byte order mark means UTF-8. Unknown labels fall back to detection.
    static (Encoding Encoding, string Name)? Named(string label)
    {
        string name = label.Trim().ToLowerInvariant();
        if (name is "utf-8" or "utf8" or "unicode-1-1-utf-8" or "utf-16" or "utf-16le" or "utf-16be" or "unicode") return (new UTF8Encoding(false, false), "utf-8");
        if (name is "windows-1252" or "iso-8859-1" or "iso8859-1" or "latin1" or "l1" or "us-ascii" or "ascii" or "cp1252" or "x-cp1252") return (Windows1252, "windows-1252");
        try
        {
            if (CodePagesEncodingProvider.Instance.GetEncoding(name) is { } paged)
                return (CodePagesEncodingProvider.Instance.GetEncoding(paged.CodePage, EncoderFallback.ReplacementFallback, DecoderFallback.ReplacementFallback)!, paged.WebName);
            var builtIn = Encoding.GetEncoding(name, EncoderFallback.ReplacementFallback, DecoderFallback.ReplacementFallback);
            return (builtIn, builtIn.WebName);
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException) { return null; }
    }

    enum Token { None, Text, Start, End }

    // A tokenizer over decoded text: text with entities decoded, start tags with the few
    // attributes the builder uses, end tags. Comments (conditional ones included), doctypes,
    // processing instructions and CDATA are skipped; the markers of downlevel-revealed
    // conditionals (<![if ...]>, <![endif]>) are dropped and their content kept, as browsers
    // show it. Raw-text elements (script, style, title, textarea, iframe, noscript, template,
    // xml islands, ...) are skipped to their end tag.
    sealed class Lexer(TextReader reader)
    {
        readonly char[] buffer = new char[1 << 16];
        int pos, len;
        string? raw;
        readonly StringBuilder name = new(), value = new();
        public Token Type;
        public string Name = "";
        public bool SelfClosing;
        public readonly StringBuilder Text = new();
        public readonly Dictionary<string, string> Attributes = new(StringComparer.Ordinal);
        // Attributes whose value exceeded the stored length (a src data URI above the image limit).
        public readonly HashSet<string> Truncated = new(StringComparer.Ordinal);

        static readonly HashSet<string> RawText = new(StringComparer.Ordinal) { "script", "style", "title", "textarea", "xmp", "iframe", "noembed", "noframes", "noscript", "template", "xml", "plaintext" };
        static readonly HashSet<string> Wanted = new(StringComparer.Ordinal) { "colspan", "rowspan", "src", "href", "alt", "start", "value" };

        int Fill(int need)
        {
            if (len - pos >= need) return len - pos;
            if (pos > 0)
            {
                Array.Copy(buffer, pos, buffer, 0, len - pos);
                len -= pos;
                pos = 0;
            }
            while (len < need && len < buffer.Length)
            {
                int read = reader.Read(buffer, len, buffer.Length - len);
                if (read == 0) break;
                len += read;
            }
            return len - pos;
        }

        int Peek(int offset = 0) => Fill(offset + 1) > offset ? buffer[pos + offset] : -1;

        static bool Space(int c) => c is ' ' or '\t' or '\n' or '\r' or '\f';
        static bool Letter(int c) => c is >= 'a' and <= 'z' or >= 'A' and <= 'Z';

        public bool Next()
        {
            Text.Clear();
            if (raw is not null)
            {
                SkipRaw(raw);
                Type = Token.End;
                Name = raw;
                raw = null;
                return true;
            }
            while (true)
            {
                if (Fill(1) == 0)
                {
                    Type = Token.Text;
                    return Text.Length > 0;
                }
                var span = buffer.AsSpan(pos, len - pos);
                int at = span.IndexOfAny('<', '&');
                if (at < 0)
                {
                    Text.Append(span);
                    pos = len;
                    if (Text.Length >= 8192) { Type = Token.Text; return true; }
                    continue;
                }
                if (at > 0)
                {
                    Text.Append(span[..at]);
                    pos += at;
                }
                if (buffer[pos] == '&')
                {
                    Entity(Text, false);
                    continue;
                }
                if (Text.Length > 0) { Type = Token.Text; return true; }
                if (Markup()) return true;
            }
        }

        // At '<': true when a tag token was read; false when markup was skipped or '<' was text.
        bool Markup()
        {
            int c1 = Peek(1);
            if (c1 == '!')
            {
                if (Peek(2) == '-' && Peek(3) == '-') { pos += 4; SkipComment(); return false; }
                if (Peek(2) == '[')
                {
                    if (Starts("<![CDATA[")) SkipUntil("]]>");
                    else SkipUntil(">");
                    return false;
                }
                SkipUntil(">");
                return false;
            }
            if (c1 == '?') { SkipUntil(">"); return false; }
            if (c1 == '/')
            {
                int c2 = Peek(2);
                if (Letter(c2))
                {
                    pos += 2;
                    Name = ReadName();
                    SkipUntil(">");
                    Type = Token.End;
                    return true;
                }
                if (c2 == '>') { pos += 3; return false; }
                if (c2 < 0) { Text.Append('<'); pos++; return false; }
                pos += 2;
                SkipUntil(">");
                return false;
            }
            if (Letter(c1))
            {
                pos++;
                Name = ReadName();
                Attributes.Clear();
                Truncated.Clear();
                SelfClosing = false;
                ReadAttributes();
                Type = Token.Start;
                if (!SelfClosing && RawText.Contains(Name)) raw = Name;
                return true;
            }
            Text.Append('<');
            pos++;
            return false;
        }

        bool Starts(string text)
        {
            if (Fill(text.Length) < text.Length) return false;
            return buffer.AsSpan(pos, text.Length).Equals(text, StringComparison.OrdinalIgnoreCase);
        }

        void SkipComment()
        {
            if (Peek() == '>') { pos++; return; }
            if (Peek() == '-' && Peek(1) == '>') { pos += 2; return; }
            while (Fill(1) > 0)
            {
                int at = buffer.AsSpan(pos, len - pos).IndexOf('-');
                if (at < 0) { pos = len; continue; }
                pos += at;
                if (Peek(1) == '-')
                {
                    if (Peek(2) == '>') { pos += 3; return; }
                    if (Peek(2) == '!' && Peek(3) == '>') { pos += 4; return; }
                }
                pos++;
            }
        }

        void SkipUntil(string end)
        {
            while (Fill(1) > 0)
            {
                int at = buffer.AsSpan(pos, len - pos).IndexOf(end[0]);
                if (at < 0) { pos = len; continue; }
                pos += at;
                if (Starts(end)) { pos += end.Length; return; }
                pos++;
            }
        }

        // To the end tag of a raw-text element, case-insensitive; to the end of the file if none.
        void SkipRaw(string element)
        {
            while (Fill(1) > 0)
            {
                int at = buffer.AsSpan(pos, len - pos).IndexOf('<');
                if (at < 0) { pos = len; continue; }
                pos += at;
                if (Peek(1) == '/' && Fill(element.Length + 3) >= element.Length + 2
                    && buffer.AsSpan(pos + 2, element.Length).Equals(element, StringComparison.OrdinalIgnoreCase)
                    && (Peek(element.Length + 2) is var after && (after < 0 || Space(after) || after is '/' or '>')))
                {
                    pos += 2 + element.Length;
                    SkipUntil(">");
                    return;
                }
                pos++;
            }
        }

        string ReadName()
        {
            name.Clear();
            int c;
            while ((c = Peek()) >= 0 && !Space(c) && c != '/' && c != '>')
            {
                if (name.Length < 64) name.Append(c is >= 'A' and <= 'Z' ? (char)(c + 32) : (char)c);
                pos++;
            }
            return name.ToString();
        }

        void ReadAttributes()
        {
            while (true)
            {
                int c;
                while (Space(c = Peek())) pos++;
                if (c < 0) return;
                if (c == '>') { pos++; return; }
                if (c == '/')
                {
                    pos++;
                    if (Peek() == '>') { pos++; SelfClosing = true; return; }
                    continue;
                }
                name.Clear();
                do
                {
                    if (name.Length < 64) name.Append(c is >= 'A' and <= 'Z' ? (char)(c + 32) : (char)c);
                    pos++;
                }
                while ((c = Peek()) >= 0 && !Space(c) && c is not ('/' or '>' or '='));
                string attribute = name.ToString();
                while (Space(c = Peek())) pos++;
                if (c != '=') { Store(attribute, ""); continue; }
                pos++;
                while (Space(c = Peek())) pos++;
                bool keep = Wanted.Contains(attribute) && !Attributes.ContainsKey(attribute);
                int cap = attribute == "src" ? MaxImageChars : 8192;
                value.Clear();
                bool truncated = false;
                if (c is '"' or '\'')
                {
                    char quote = (char)c;
                    pos++;
                    while (Fill(1) > 0)
                    {
                        var span = buffer.AsSpan(pos, len - pos);
                        int at = keep ? span.IndexOfAny(quote, '&') : span.IndexOf(quote);
                        int take = at < 0 ? span.Length : at;
                        if (keep && take > 0)
                        {
                            int room = Math.Max(0, cap - value.Length);
                            if (take > room) truncated = true;
                            value.Append(span[..Math.Min(take, room)]);
                        }
                        pos += take;
                        if (at < 0) continue;
                        if (buffer[pos] == quote) { pos++; break; }
                        if (value.Length < cap) Entity(value, true);
                        else { truncated = true; pos++; }
                    }
                }
                else
                    while ((c = Peek()) >= 0 && !Space(c) && c != '>')
                    {
                        if (keep && c == '&' && value.Length < cap) { Entity(value, true); continue; }
                        if (keep) { if (value.Length < cap) value.Append((char)c); else truncated = true; }
                        pos++;
                    }
                if (keep)
                {
                    Attributes[attribute] = value.ToString();
                    if (truncated) Truncated.Add(attribute);
                }
            }
        }

        void Store(string attribute, string text)
        {
            if (Wanted.Contains(attribute) && !Attributes.ContainsKey(attribute)) Attributes[attribute] = text;
        }

        // At '&': a numeric or named character reference; an unknown one stays literal text.
        void Entity(StringBuilder into, bool attribute)
        {
            int c1 = Peek(1);
            if (c1 == '#')
            {
                bool hex = Peek(2) is 'x' or 'X';
                int at = hex ? 3 : 2, digits = 0;
                long code = 0;
                int c;
                while ((c = Peek(at + digits)) >= 0 && (hex ? Uri.IsHexDigit((char)c) : c is >= '0' and <= '9'))
                {
                    if (code <= 0x10FFFF) code = code * (hex ? 16 : 10) + (hex ? Uri.FromHex((char)c) : c - '0');
                    digits++;
                }
                if (digits == 0) { into.Append('&'); pos++; return; }
                pos += at + digits;
                if (Peek() == ';') pos++;
                into.Append(Character(code));
                return;
            }
            int length = 0;
            while (length < 32 && Peek(1 + length) is var c and >= 0 && (Letter(c) || c is >= '0' and <= '9')) length++;
            if (length > 0)
            {
                string candidate = new(buffer, pos + 1, length);
                if (Peek(1 + length) == ';' && Entities.Named.TryGetValue(candidate, out string? text))
                {
                    into.Append(text);
                    pos += length + 2;
                    return;
                }
                // Legacy names without a semicolon, as browsers accept them (&nbsp, &amp, &copy...);
                // in attributes not when followed by a letter, digit or '='.
                for (int n = Math.Min(length, 6); n >= 2; n--)
                    if (Entities.Legacy.TryGetValue(candidate[..n], out string? legacy) && !(attribute && (n < length || Peek(1 + n) == '=')))
                    {
                        into.Append(legacy);
                        pos += n + 1;
                        return;
                    }
            }
            into.Append('&');
            pos++;
        }

        static string Character(long code)
        {
            if (code is >= 0x80 and <= 0x9F) return Windows1252.GetString([(byte)code]);
            if (code == 0 || code > 0x10FFFF || code is >= 0xD800 and <= 0xDFFF) return "�";
            return char.ConvertFromUtf32((int)code);
        }
    }

    // Named character references: the Latin-1 set (also accepted without a semicolon) and the
    // other HTML 4 names.
    static class Entities
    {
        public static readonly Dictionary<string, string> Named = new(StringComparer.Ordinal);
        public static readonly Dictionary<string, string> Legacy = new(StringComparer.Ordinal);

        static Entities()
        {
            const string latin = "nbsp iexcl cent pound curren yen brvbar sect uml copy ordf laquo not shy reg macr deg plusmn sup2 sup3 acute micro para middot cedil sup1 ordm raquo frac14 frac12 frac34 iquest "
                + "Agrave Aacute Acirc Atilde Auml Aring AElig Ccedil Egrave Eacute Ecirc Euml Igrave Iacute Icirc Iuml ETH Ntilde Ograve Oacute Ocirc Otilde Ouml times Oslash Ugrave Uacute Ucirc Uuml Yacute THORN szlig "
                + "agrave aacute acirc atilde auml aring aelig ccedil egrave eacute ecirc euml igrave iacute icirc iuml eth ntilde ograve oacute ocirc otilde ouml divide oslash ugrave uacute ucirc uuml yacute thorn yuml";
            int code = 160;
            foreach (string entity in latin.Split(' '))
                Named[entity] = Legacy[entity] = ((char)code++).ToString();
            foreach (var (entity, value) in new[] { ("quot", 34), ("amp", 38), ("lt", 60), ("gt", 62) })
                Named[entity] = Legacy[entity] = ((char)value).ToString();
            const string more = "apos 39 OElig 338 oelig 339 Scaron 352 scaron 353 Yuml 376 fnof 402 circ 710 tilde 732 ensp 8194 emsp 8195 thinsp 8201 zwnj 8204 zwj 8205 lrm 8206 rlm 8207 "
                + "ndash 8211 mdash 8212 lsquo 8216 rsquo 8217 sbquo 8218 ldquo 8220 rdquo 8221 bdquo 8222 dagger 8224 Dagger 8225 bull 8226 hellip 8230 permil 8240 prime 8242 Prime 8243 "
                + "lsaquo 8249 rsaquo 8250 oline 8254 frasl 8260 euro 8364 trade 8482 larr 8592 uarr 8593 rarr 8594 darr 8595 harr 8596 minus 8722 asymp 8776 ne 8800 le 8804 ge 8805 infin 8734 check 10003 "
                // The remaining HTML 4 names: Greek letters, mathematical and technical symbols.
                + "Alpha 913 Beta 914 Gamma 915 Delta 916 Epsilon 917 Zeta 918 Eta 919 Theta 920 Iota 921 Kappa 922 Lambda 923 Mu 924 Nu 925 Xi 926 Omicron 927 Pi 928 Rho 929 "
                + "Sigma 931 Tau 932 Upsilon 933 Phi 934 Chi 935 Psi 936 Omega 937 alpha 945 beta 946 gamma 947 delta 948 epsilon 949 zeta 950 eta 951 theta 952 iota 953 "
                + "kappa 954 lambda 955 mu 956 nu 957 xi 958 omicron 959 pi 960 rho 961 sigmaf 962 sigma 963 tau 964 upsilon 965 phi 966 chi 967 psi 968 omega 969 thetasym 977 "
                + "upsih 978 piv 982 image 8465 weierp 8472 real 8476 alefsym 8501 crarr 8629 lArr 8656 uArr 8657 rArr 8658 dArr 8659 hArr 8660 forall 8704 part 8706 exist 8707 "
                + "empty 8709 nabla 8711 isin 8712 notin 8713 ni 8715 prod 8719 sum 8721 lowast 8727 radic 8730 prop 8733 ang 8736 and 8743 or 8744 cap 8745 cup 8746 there4 8756 "
                + "sim 8764 cong 8773 equiv 8801 sub 8834 sup 8835 nsub 8836 sube 8838 supe 8839 oplus 8853 otimes 8855 perp 8869 sdot 8901 lceil 8968 rceil 8969 lfloor 8970 "
                + "rfloor 8971 lang 10216 rang 10217 loz 9674 spades 9824 clubs 9827 hearts 9829 diams 9830";
            var parts = more.Split(' ');
            for (int i = 0; i + 1 < parts.Length; i += 2)
                Named[parts[i]] = ((char)int.Parse(parts[i + 1], CultureInfo.InvariantCulture)).ToString();
        }
    }

    internal sealed class TableStat
    {
        public int Width, Rows, Cells;
        public bool Nested;
    }

    // Image parts (written in the first pass, in source order), hyperlink and linked-image
    // relationships, styles and content types of the internal package.
    sealed class Package
    {
        readonly ZipArchive zip;
        readonly List<(string Id, string Type, string Target, bool External)> rels = [];
        readonly Dictionary<string, int> links = new(StringComparer.Ordinal);
        readonly Dictionary<string, string> linked = new(StringComparer.Ordinal);
        readonly SortedSet<string> extensions = new(StringComparer.Ordinal);
        public readonly List<string> LinkIds = [""];
        public readonly List<(string? Embed, string? Link, string Alt)> Images = [];
        long imageBytes;
        public int Embedded;
        const int MaxLinks = 10_000, MaxLinked = 50_000;

        public Package(ZipArchive zip)
        {
            this.zip = zip;
            rels.Add(("rId1", Relationships + "styles", "styles.xml", false));
        }

        string Add(string type, string target, bool external)
        {
            string id = "rId" + (rels.Count + 1).ToString(CultureInfo.InvariantCulture);
            rels.Add((id, type, target, external));
            return id;
        }

        // An absolute http, https or mailto target becomes a hyperlink; it is never fetched.
        public int Link(string? href)
        {
            if (href is null) return 0;
            href = href.Trim();
            if (href.Length is 0 or > 2048 || !Uri.TryCreate(href, UriKind.Absolute, out var uri) || uri.Scheme is not ("http" or "https" or "mailto")) return 0;
            if (links.TryGetValue(href, out int index)) return index;
            if (LinkIds.Count > MaxLinks) return 0;
            LinkIds.Add(Add(Relationships + "hyperlink", href, true));
            return links[href] = LinkIds.Count - 1;
        }

        // A data: URI with base64 PNG, JPEG, GIF or BMP bytes is embedded (typed by its signature,
        // not by its declared type); any other source is recorded as a linked image, never fetched.
        public void AddImage(string src, bool truncated, string alt)
        {
            string? embed = null, link;
            src = src.Trim();
            if (src.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
            {
                int comma = src.IndexOf(',');
                string header = comma < 0 ? src[5..Math.Min(src.Length, 69)] : src[5..comma];
                string declared = Clean(header.Split(';')[0].Trim());
                if (declared.Length > 64) declared = declared[..64];
                string? problem = null;
                byte[]? bytes = null;
                string? extension = null;
                if (truncated) problem = "larger than the 8 MB image limit";
                else if (comma < 0 || !header.Contains(";base64", StringComparison.OrdinalIgnoreCase)) problem = "not base64 image data";
                else if ((bytes = Base64(src.AsSpan(comma + 1))) is null) problem = "invalid base64 data";
                else if ((extension = Signature(bytes)) is null) problem = "not a PNG, JPEG, GIF or BMP image";
                else if (Embedded >= MaxImages) problem = "more than 10000 embedded images";
                if (problem is null)
                {
                    imageBytes += bytes!.Length;
                    if (imageBytes > MaxImageBytes) throw Limit(FormattableString.Invariant($"embeds more than {MaxImageBytes} bytes of images"));
                    Embedded++;
                    string part = "media/image" + Embedded.ToString(CultureInfo.InvariantCulture) + "." + extension;
                    var entry = zip.CreateEntry("word/" + part, extension == "bmp" ? CompressionLevel.Fastest : CompressionLevel.NoCompression);
                    using (var stream = entry.Open()) stream.Write(bytes);
                    extensions.Add(extension!);
                    embed = Add(Relationships + "image", part, false);
                    link = null;
                }
                else link = Linked("data:" + declared + " (not embedded: " + problem + ")");
            }
            else link = Linked(src.Length > 200 ? Clean(src[..200]) + "..." : Clean(src));
            Images.Add((embed, link, alt.Length > 200 ? alt[..200] : alt));
        }

        string? Linked(string target)
        {
            if (linked.TryGetValue(target, out string? id)) return id;
            if (linked.Count >= MaxLinked) return null;
            return linked[target] = Add(Relationships + "image", target, true);
        }

        static string Clean(string text) => new(text.Where(c => c >= ' ' && c != '\u007f').ToArray());

        static byte[]? Base64(ReadOnlySpan<char> data)
        {
            var chars = new char[data.Length + 3];
            int n = 0;
            foreach (char c in data)
            {
                if (c is ' ' or '\t' or '\r' or '\n' or '\f') continue;
                if (c == '=') break;
                if (c is >= 'A' and <= 'Z' or >= 'a' and <= 'z' or >= '0' and <= '9' or '+' or '/') chars[n++] = c;
                else if (c == '-') chars[n++] = '+';
                else if (c == '_') chars[n++] = '/';
                else return null;
            }
            if (n % 4 == 1) return null;
            while (n % 4 != 0) chars[n++] = '=';
            var bytes = new byte[n / 4 * 3];
            return System.Convert.TryFromBase64Chars(chars.AsSpan(0, n), bytes, out int written) ? bytes[..written] : null;
        }

        static string? Signature(byte[] b)
        {
            if (b.Length >= 8 && b.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 })) return "png";
            if (b.Length >= 3 && b[0] == 0xFF && b[1] == 0xD8 && b[2] == 0xFF) return "jpeg";
            if (b.Length >= 6 && (b.AsSpan(0, 6).SequenceEqual("GIF87a"u8) || b.AsSpan(0, 6).SequenceEqual("GIF89a"u8))) return "gif";
            if (b.Length >= 14 && b[0] == 'B' && b[1] == 'M') return "bmp";
            return null;
        }

        void Part(string name, string xml)
        {
            using var stream = zip.CreateEntry(name, CompressionLevel.Fastest).Open();
            stream.Write(new UTF8Encoding(false).GetBytes(xml));
        }

        public void Finish()
        {
            var text = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            foreach (var (id, type, target, external) in rels)
                text.Append("<Relationship Id=\"").Append(id).Append("\" Type=\"").Append(type).Append("\" Target=\"").Append(Escape(target, true)).Append(external ? "\" TargetMode=\"External\"/>" : "\"/>");
            Part("word/_rels/document.xml.rels", text.Append("</Relationships>").ToString());
            var styles = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:styles xmlns:w=\"" + W + "\"><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>");
            for (int level = 1; level <= 6; level++)
                styles.Append(CultureInfo.InvariantCulture, $"<w:style w:type=\"paragraph\" w:styleId=\"Heading{level}\"><w:name w:val=\"heading {level}\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"{level - 1}\"/></w:pPr></w:style>");
            Part("word/styles.xml", styles.Append("</w:styles>").ToString());
            var types = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            foreach (string extension in extensions)
                types.Append("<Default Extension=\"").Append(extension).Append("\" ContentType=\"image/").Append(extension).Append("\"/>");
            types.Append("<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>");
            Part("[Content_Types].xml", types.ToString());
            Part("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"" + Relationships + "officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        }
    }

    // XML text: markup characters escaped, characters XML cannot hold (controls other than tab
    // and line breaks, unpaired surrogates, U+FFFE/U+FFFF) removed.
    internal static string Escape(string text, bool attribute = false)
    {
        StringBuilder? result = null;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            string? replace = c switch
            {
                '&' => "&amp;",
                '<' => "&lt;",
                '>' => "&gt;",
                '"' when attribute => "&quot;",
                '\t' or '\n' or '\r' when attribute => "&#" + ((int)c).ToString(CultureInfo.InvariantCulture) + ";",
                _ when c < ' ' && c is not ('\t' or '\n' or '\r') => "",
                '￾' or '￿' => "",
                _ when char.IsHighSurrogate(c) && !(i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) => "",
                _ when char.IsLowSurrogate(c) && !(i > 0 && char.IsHighSurrogate(text[i - 1])) => "",
                _ => null,
            };
            if (replace is null) { result?.Append(c); continue; }
            result ??= new StringBuilder(text, 0, i, text.Length + 16);
            result.Append(replace);
        }
        return result?.ToString() ?? text;
    }

    sealed class CountingStream(Stream inner) : Stream
    {
        public long Count;
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => Count;
        public override long Position { get => Count; set => throw new NotSupportedException(); }
        public override void Flush() => inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count)
        {
            Count += count;
            if (Count > MaxDocumentBytes) throw DocumentTooLarge();
            inner.Write(buffer, offset, count);
        }
        public override void Write(ReadOnlySpan<byte> buffer)
        {
            Count += buffer.Length;
            if (Count > MaxDocumentBytes) throw DocumentTooLarge();
            inner.Write(buffer);
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) inner.Dispose();
            base.Dispose(disposing);
        }
    }

    // The document model. Tracked elements (blocks, headings, pre, lists and items, tables, rows
    // and cells) sit on a bounded stack with HTML's implied end tags; inline formatting and links
    // are tracked separately and reset at cell boundaries; span, font, a without a usable href
    // and unknown tags are transparent. The first pass only measures (no xml and no sheets); the
    // second writes either the document (xml, with package) or the worksheets (sheets, without
    // package: links and images have no place in a cell).
    sealed class Builder(TextWriter? xml, Package? package, List<TableStat> stats, HtmlSheets? sheets = null)
    {
        readonly bool measuring = xml is null && sheets is null;
        enum Kind { Block, Heading, Pre, List, Item, Table, Row, Cell }
        enum Mode { Normal, Unwrapped, Flat }

        sealed class Open
        {
            public Kind Kind;
            public string Name = "";
            public int Level;
            public bool Ordered;
            public int Counter = 1;
            public TableState? Table;
            public int FormatMark, LinkSave;
            public bool Wrote;
        }

        sealed class TableState
        {
            public Mode Mode;
            public int Index, Width, Rows, Cells, Col, RowCells, CellIndex, ChunkRows, ChunkCells;
            public long ChunkEstimate;
            public bool Nested, XmlOpen, RowXml, ParentBody;
            // An outermost table: its worksheet, and the rows written so far.
            public HtmlSheet? Sheet;
            public int SheetRow;
            public Open? ParentCell;
            public readonly List<int> Remaining = [], Span = [];
            public readonly List<bool> Head = [];
            public readonly List<string> Fostered = [];
        }

        readonly struct Segment(string? text, int flags, int link, int image)
        {
            public readonly string? Text = text;
            public readonly int Flags = flags, Link = link, Image = image;
        }

        static readonly HashSet<string> BlockNames = new(StringComparer.Ordinal) { "address", "article", "aside", "blockquote", "center", "details", "dialog", "div", "dl", "fieldset", "figcaption", "figure", "footer", "form", "header", "hgroup", "main", "nav", "section", "summary", "legend", "caption" };
        static readonly HashSet<string> Skipped = new(StringComparer.Ordinal) { "svg", "math", "canvas", "video", "audio", "object", "applet", "select", "datalist", "button", "frameset", "map" };
        static readonly HashSet<string> Void = new(StringComparer.Ordinal) { "area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr", "keygen", "frame", "basefont", "bgsound" };
        static readonly HashSet<string> HeadElements = new(StringComparer.Ordinal) { "head", "html", "meta", "link", "base", "title", "style", "script", "noscript", "template", "xml" };
        static readonly Dictionary<string, int> FormatBits = new[]
        {
            ("b", 1), ("strong", 1), ("th", 1), ("i", 2), ("em", 2), ("cite", 2), ("dfn", 2), ("var", 2),
            ("u", 4), ("ins", 4), ("s", 8), ("strike", 8), ("del", 8), ("sup", 16), ("sub", 32),
        }.ToDictionary(p => p.Item1, p => p.Item2, StringComparer.Ordinal);

        static readonly Dictionary<string, string> NoAttributes = new(StringComparer.Ordinal);
        readonly List<Open> stack = [];
        readonly List<(string Name, int Bit)> formats = [];
        readonly List<Segment> segments = [];
        readonly StringBuilder run = new();
        int flags, link, runFlags, runLink, paragraphLength, paragraphImages, preDepth;
        bool pendingSpace, preStart, inHead, lastBreak, separator;
        string? pendingMarker, skipName;
        int skipDepth, tableCounter, imageCounter;
        long tags, paragraphs, cells, estimate;
        public int BodyBlocks { get; private set; }
        public int Tables { get; private set; }
        public List<HtmlSheet> Sheets { get; } = [];

        public void Start(string name, Dictionary<string, string> attributes, bool selfClosing, HashSet<string> truncated)
        {
            if (++tags > MaxTags) throw Limit(FormattableString.Invariant($"has more than {MaxTags} tags"));
            if (skipName is not null)
            {
                if (name == skipName && !selfClosing) skipDepth++;
                return;
            }
            if (name.Contains(':'))
            {
                // VML drawings (v:*) are skipped with their content; Office markup such as o:p or
                // w:sdt and smart tags are transparent, so their text stays.
                if (name.StartsWith("v:", StringComparison.Ordinal) && !selfClosing) { skipName = name; skipDepth = 1; }
                return;
            }
            if (inHead && !HeadElements.Contains(name)) inHead = false;
            switch (name)
            {
                case "head": inHead = true; return;
                case "html" or "body": inHead = false; return;
                case "br": Break(); return;
                case "img": Image(attributes, truncated); return;
                case "hr": CloseParagraphElement(); Boundary(); return;
                case "p": CloseParagraphElement(); Boundary(); Push(Kind.Block, name); return;
                case "h1" or "h2" or "h3" or "h4" or "h5" or "h6":
                    CloseParagraphElement();
                    PopTo(o => o.Kind == Kind.Heading, CellScope);
                    Boundary();
                    Push(Kind.Heading, name).Level = name[1] - '0';
                    return;
                case "pre" or "listing":
                    CloseParagraphElement();
                    Boundary();
                    Push(Kind.Pre, name);
                    preDepth++;
                    preStart = true;
                    return;
                case "ul" or "ol" or "menu" or "dir":
                    {
                        CloseParagraphElement();
                        Boundary();
                        pendingMarker = null;
                        var list = Push(Kind.List, name);
                        list.Ordered = name == "ol";
                        if (list.Ordered && Number(attributes, "start") is int start) list.Counter = start;
                        return;
                    }
                case "li": Item(attributes); return;
                case "dt" or "dd":
                    PopTo(o => o.Kind == Kind.Block && o.Name is "dt" or "dd", o => o.Kind is Kind.Cell or Kind.Table or Kind.List);
                    CloseParagraphElement();
                    Boundary();
                    Push(Kind.Block, name);
                    return;
                case "table": StartTable(); return;
                case "tr": StartRow(); return;
                case "td" or "th": StartCell(name, attributes); return;
                case "thead" or "tbody" or "tfoot" or "colgroup": TableSection(); return;
                case "caption": TableSection(); Boundary(); Push(Kind.Block, name); return;
                case "a": FlushSpace(); link = attributes.TryGetValue("href", out string? href) ? package?.Link(href) ?? 0 : 0; return;
            }
            if (FormatBits.TryGetValue(name, out int bit))
            {
                FlushSpace();
                if (formats.Count < 64) formats.Add((name, bit));
                Flags();
                return;
            }
            if (Skipped.Contains(name))
            {
                if (!selfClosing) { skipName = name; skipDepth = 1; }
                return;
            }
            if (BlockNames.Contains(name))
            {
                CloseParagraphElement();
                Boundary();
                Push(Kind.Block, name);
            }
        }

        public void End(string name)
        {
            if (skipName is not null)
            {
                if (name == skipName && --skipDepth == 0) skipName = null;
                return;
            }
            if (name.Contains(':')) return;
            switch (name)
            {
                case "head": inHead = false; return;
                case "br": Break(); return;
                case "p": if (!PopTo(o => o.Kind == Kind.Block && o.Name == "p", CellScope)) Boundary(); return;
                case "h1" or "h2" or "h3" or "h4" or "h5" or "h6": PopTo(o => o.Kind == Kind.Heading, CellScope); return;
                case "pre" or "listing": PopTo(o => o.Kind == Kind.Pre, CellScope); return;
                case "ul" or "ol" or "menu" or "dir": PopTo(o => o.Kind == Kind.List, CellScope); return;
                case "li": PopTo(o => o.Kind == Kind.Item, o => o.Kind is Kind.Cell or Kind.Table or Kind.List); return;
                case "dt" or "dd": PopTo(o => o.Kind == Kind.Block && o.Name is "dt" or "dd", CellScope); return;
                case "table": PopTo(o => o.Kind == Kind.Table, _ => false); return;
                case "tr": PopTo(o => o.Kind == Kind.Row, o => o.Kind == Kind.Table); return;
                case "td" or "th": PopTo(o => o.Kind == Kind.Cell, o => o.Kind == Kind.Table); return;
                case "thead" or "tbody" or "tfoot": TableSection(); return;
                case "a": FlushSpace(); link = 0; return;
            }
            if (FormatBits.ContainsKey(name))
            {
                int mark = CellFormatMark();
                for (int i = formats.Count - 1; i >= mark; i--)
                    if (formats[i].Name == name) { formats.RemoveAt(i); break; }
                FlushSpace();
                Flags();
                return;
            }
            if (BlockNames.Contains(name)) PopTo(o => o.Kind == Kind.Block && o.Name == name, CellScope);
        }

        public void Text(StringBuilder text)
        {
            if (skipName is not null) return;
            if (inHead)
            {
                bool blank = true;
                foreach (var chunk in text.GetChunks())
                    if (chunk.Span.ContainsAnyExcept(" \t\r\n\f ")) { blank = false; break; }
                if (blank) return;
                inHead = false;
            }
            bool pre = preDepth > 0;
            foreach (var chunk in text.GetChunks())
                foreach (char c in chunk.Span)
                {
                    if (pre)
                    {
                        if (c == '\r') continue;
                        if (preStart) { preStart = false; if (c == '\n') continue; }
                        if (c == '\n') Break();
                        else if (c == '\t') Append('\t');
                        else if (c >= ' ') Append(c == ' ' ? ' ' : c);
                        continue;
                    }
                    if (c is ' ' or '\t' or '\n' or '\r' or '\f' or ' ')
                    {
                        if (paragraphLength > 0 && !lastBreak) pendingSpace = true;
                        continue;
                    }
                    if (c < ' ' || c is '￾' or '￿' or '﻿') continue;
                    if (separator) Literal(" | ");
                    else if (pendingSpace) { pendingSpace = false; Append(' '); }
                    Append(c);
                    if (paragraphLength >= MaxParagraphCharacters) Boundary();
                }
        }

        public void Finish()
        {
            if (skipName is not null) skipName = null;
            while (stack.Count > 0) Close();
            Boundary();
        }

        // Paragraph content.
        void Append(char c)
        {
            preStart = false;
            if (run.Length > 0 && (flags != runFlags || link != runLink)) CloseRun();
            if (run.Length == 0) { runFlags = flags; runLink = link; }
            run.Append(c);
            paragraphLength++;
            lastBreak = c == '\n';
            // A very long paragraph continues in the next one, preferably after a space.
            if (c == ' ' && paragraphLength >= SplitCharacters) Boundary();
        }

        void Break()
        {
            if (skipName is not null || inHead) return;
            pendingSpace = false;
            Append('\n');
        }

        void Literal(string text)
        {
            pendingSpace = separator = false;
            foreach (char c in text) Append(c);
        }

        void CloseRun()
        {
            if (run.Length == 0) return;
            segments.Add(new(run.ToString(), runFlags, runLink, -1));
            run.Clear();
            if (segments.Count >= MaxRuns) Boundary();
        }

        // A collapsed space keeps the formatting of the text before it: "<b>x</b> y" puts the
        // space in the plain run, as a browser selection would.
        void FlushSpace()
        {
            if (pendingSpace && !separator && skipName is null && !inHead) { pendingSpace = false; Append(' '); }
        }

        void Flags()
        {
            flags = 0;
            foreach (var (_, bit) in formats) flags |= bit;
        }

        void Image(Dictionary<string, string> attributes, HashSet<string> truncated)
        {
            if (package is null || inHead || !attributes.TryGetValue("src", out string? src) || string.IsNullOrWhiteSpace(src)) return;
            int ordinal = imageCounter++;
            if (measuring) package.AddImage(src, truncated.Contains("src"), attributes.GetValueOrDefault("alt") ?? "");
            if (paragraphImages >= MaxParagraphImages) Boundary();
            CloseRun();
            if (separator) { Literal(" | "); CloseRun(); }
            else if (pendingSpace) { pendingSpace = false; Append(' '); CloseRun(); }
            segments.Add(new(null, 0, link, ordinal));
            paragraphImages++;
            paragraphLength++;
            lastBreak = false;
        }

        // Ends the current paragraph: writes it unless it holds nothing but white space.
        void Boundary()
        {
            CloseRun();
            pendingSpace = separator = false;
            lastBreak = false;
            bool pre = preDepth > 0;
            int first = 0, last = segments.Count - 1;
            string Trim(string text, bool start, bool end)
            {
                if (pre) return start && end ? text.Trim('\n') : start ? text.TrimStart('\n') : end ? text.TrimEnd('\n') : text;
                return start && end ? text.Trim(' ', '\n') : start ? text.TrimStart(' ', '\n') : end ? text.TrimEnd(' ', '\n') : text;
            }
            while (first <= last && segments[first].Text is { } t && Trim(t, true, false).Length == 0) first++;
            while (last >= first && segments[last].Text is { } t && Trim(t, false, true).Length == 0) last--;
            if (first > last)
            {
                segments.Clear();
                paragraphLength = paragraphImages = 0;
                return;
            }
            if (++paragraphs > MaxParagraphs) throw Limit("has more than 3 million paragraphs");
            var parts = new List<Segment>(last - first + 2);
            if (pendingMarker is not null) parts.Add(new(pendingMarker, 0, 0, -1));
            pendingMarker = null;
            long characters = 0;
            for (int i = first; i <= last; i++)
            {
                var s = segments[i];
                if (s.Text is not null)
                {
                    string text = Trim(s.Text, i == first, i == last);
                    if (text.Length == 0) continue;
                    characters += text.Length;
                    // Fewer runs keep the snapshot within the part limit: text with the same
                    // formatting joins the run before it, and so does a lone space unless that
                    // run is underlined or struck through (where the space would show).
                    if (parts.Count > 0 && parts[^1] is { Text: { } before } previous && previous.Link == s.Link
                        && (previous.Flags == s.Flags || (text.AsSpan().Trim(' ').IsEmpty && (previous.Flags & 12) == 0)))
                    {
                        parts[^1] = new(before + text, previous.Flags, previous.Link, -1);
                        continue;
                    }
                    s = new(text, s.Flags, s.Link, -1);
                }
                else characters += 300;
                parts.Add(s);
            }
            segments.Clear();
            paragraphLength = paragraphImages = 0;
            estimate += 110 + characters + characters / 8;
            if (sheets is not null && Target() is { Cell.Table.Sheet: not null }) sheets.Text(parts.Select(s => s.Text!));
            if (xml is null) return;
            Write(Paragraph(parts, CurrentHeading()));
        }

        string Paragraph(List<Segment> parts, int heading)
        {
            var p = new StringBuilder("<p>");
            if (heading > 0) p.Append("<pPr><pStyle w:val=\"Heading").Append(heading).Append("\"/></pPr>");
            int open = 0;
            foreach (var s in parts)
            {
                if (s.Link != open)
                {
                    if (open != 0) p.Append("</hyperlink>");
                    if (s.Link != 0) p.Append("<hyperlink r:id=\"").Append(package!.LinkIds[s.Link]).Append("\">");
                    open = s.Link;
                }
                if (s.Text is null)
                {
                    var (embed, linked, alt) = package!.Images[s.Image];
                    p.Append("<r><drawing><wp:inline><wp:docPr id=\"").Append(s.Image + 1).Append("\" name=\"Picture ").Append(s.Image + 1).Append('"');
                    if (alt.Length > 0) p.Append(" descr=\"").Append(Escape(alt, true)).Append('"');
                    p.Append("/><a:graphic><a:graphicData><a:blip");
                    if (embed is not null) p.Append(" r:embed=\"").Append(embed).Append('"');
                    else if (linked is not null) p.Append(" r:link=\"").Append(linked).Append('"');
                    p.Append("/></a:graphicData></a:graphic></wp:inline></drawing></r>");
                    continue;
                }
                p.Append("<r>");
                if (s.Flags != 0)
                {
                    p.Append("<rPr>");
                    if ((s.Flags & 1) != 0) p.Append("<b/>");
                    if ((s.Flags & 2) != 0) p.Append("<i/>");
                    if ((s.Flags & 8) != 0) p.Append("<strike/>");
                    if ((s.Flags & 4) != 0) p.Append("<u w:val=\"single\"/>");
                    if ((s.Flags & 16) != 0) p.Append("<vertAlign w:val=\"superscript\"/>");
                    else if ((s.Flags & 32) != 0) p.Append("<vertAlign w:val=\"subscript\"/>");
                    p.Append("</rPr>");
                }
                int start = 0;
                string text = s.Text;
                for (int i = 0; i <= text.Length; i++)
                {
                    if (i < text.Length && text[i] is not ('\n' or '\t')) continue;
                    if (i > start)
                    {
                        string piece = text[start..i];
                        p.Append(piece[0] == ' ' || piece[^1] == ' ' || piece.Contains("  ", StringComparison.Ordinal) ? "<t xml:space=\"preserve\">" : "<t>").Append(Escape(piece)).Append("</t>");
                    }
                    if (i < text.Length) p.Append(text[i] == '\n' ? "<br/>" : "<tab/>");
                    start = i + 1;
                }
                p.Append("</r>");
            }
            if (open != 0) p.Append("</hyperlink>");
            return p.Append("</p>").ToString();
        }

        // Where a finished paragraph goes: its cell, the body, or (text inside a table but outside
        // its cells, which browsers move before the table) next to the table.
        void Write(string paragraph)
        {
            var (cell, table) = Target();
            if (table is not null)
            {
                if (table.RowXml) { table.Fostered.Add(paragraph); return; }
                if (table.XmlOpen) CloseTableXml(table);
                WriteBeside(table, paragraph);
                return;
            }
            xml!.Write(paragraph);
            if (cell is not null) cell.Wrote = true;
            else BodyBlock();
        }

        void WriteBeside(TableState table, string paragraph)
        {
            xml!.Write(paragraph);
            if (table.ParentCell is not null) table.ParentCell.Wrote = true;
            else if (table.ParentBody) BodyBlock();
        }

        void BodyBlock()
        {
            if (++BodyBlocks > MaxBodyBlocks) throw Limit("has more than 1 million top-level blocks");
        }

        (Open? Cell, TableState? Table) Target()
        {
            for (int i = stack.Count - 1; i >= 0; i--)
            {
                var o = stack[i];
                if (o.Table is null || o.Table.Mode != Mode.Normal || o.Kind is not (Kind.Cell or Kind.Row or Kind.Table)) continue;
                return o.Kind == Kind.Cell ? (o, null) : (null, o.Table);
            }
            return (null, null);
        }

        int CurrentHeading()
        {
            for (int i = stack.Count - 1; i >= 0; i--)
            {
                if (stack[i].Kind == Kind.Heading) return stack[i].Level;
                if (stack[i].Kind is Kind.Cell or Kind.Table) return 0;
            }
            return 0;
        }

        // The tracked element stack.
        static bool CellScope(Open o) => o.Kind is Kind.Cell or Kind.Table;

        Open Push(Kind kind, string name, TableState? table = null)
        {
            if (stack.Count >= MaxDepth) throw Limit("nests elements more than 256 levels deep");
            var open = new Open { Kind = kind, Name = name, Table = table };
            stack.Add(open);
            return open;
        }

        bool PopTo(Func<Open, bool> match, Func<Open, bool> stop)
        {
            for (int i = stack.Count - 1; i >= 0; i--)
            {
                if (match(stack[i]))
                {
                    while (stack.Count > i) Close();
                    return true;
                }
                if (stop(stack[i])) return false;
            }
            return false;
        }

        void PopAbove(int index)
        {
            while (stack.Count > index + 1) Close();
        }

        void CloseParagraphElement() => PopTo(o => o.Kind == Kind.Block && o.Name == "p", CellScope);

        int CellFormatMark()
        {
            for (int i = stack.Count - 1; i >= 0; i--)
                if (stack[i].Kind == Kind.Cell) return stack[i].FormatMark;
            return 0;
        }

        // Closes the innermost tracked element: its paragraph ends first, so a heading's text
        // keeps the heading style.
        void Close()
        {
            var o = stack[^1];
            switch (o.Kind)
            {
                case Kind.Cell:
                    if (o.Table!.Mode != Mode.Flat) Boundary();
                    EndCell(o);
                    break;
                case Kind.Row:
                    Boundary();
                    EndRow(o.Table!);
                    break;
                case Kind.Table:
                    Boundary();
                    EndTable(o.Table!);
                    break;
                case Kind.Item or Kind.List:
                    Boundary();
                    pendingMarker = null;
                    break;
                case Kind.Pre:
                    Boundary();
                    preDepth--;
                    break;
                default:
                    Boundary();
                    break;
            }
            stack.RemoveAt(stack.Count - 1);
        }

        // Lists: a literal marker starts the item's first paragraph ("- ", or "1. ", "2. "...),
        // indented by two spaces per nesting level, because the readers do not resolve numbering.
        void Item(Dictionary<string, string> attributes)
        {
            PopTo(o => o.Kind == Kind.Item, o => o.Kind is Kind.Cell or Kind.Table or Kind.List);
            CloseParagraphElement();
            Boundary();
            Open? list = null;
            int level = 0;
            for (int i = stack.Count - 1; i >= 0 && stack[i].Kind is not (Kind.Cell or Kind.Table); i--)
                if (stack[i].Kind == Kind.List) { level++; list ??= stack[i]; }
            string marker = "- ";
            if (list is { Ordered: true })
            {
                if (Number(attributes, "value") is int value) list.Counter = value;
                marker = list.Counter.ToString(CultureInfo.InvariantCulture) + ". ";
                list.Counter++;
            }
            pendingMarker = new string(' ', 2 * Math.Max(0, level - 1)) + marker;
            Push(Kind.Item, "li");
        }

        static int? Number(Dictionary<string, string> attributes, string name)
        {
            if (!attributes.TryGetValue(name, out string? text)) return null;
            text = text.Trim();
            int length = 0;
            while (length < text.Length && length < 9 && (char.IsAsciiDigit(text[length]) || length == 0 && text[0] == '-')) length++;
            return int.TryParse(text.AsSpan(0, length), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int number) ? number : null;
        }

        // Tables.
        int InnermostTable()
        {
            for (int i = stack.Count - 1; i >= 0; i--)
                if (stack[i].Kind == Kind.Table) return i;
            return -1;
        }

        void StartTable()
        {
            CloseParagraphElement();
            Boundary();
            // A table directly inside a table but outside a cell is placed in a cell of its own.
            for (int i = stack.Count - 1; i >= 0; i--)
            {
                if (stack[i].Kind == Kind.Cell) break;
                if (stack[i].Kind is Kind.Row or Kind.Table) { StartCell("td", NoAttributes); break; }
            }
            int depth = stack.Count(o => o.Kind == Kind.Table);
            var table = new TableState();
            if (depth >= MaxTableDepth) table.Mode = Mode.Flat;
            else
            {
                table.Index = tableCounter++;
                if (measuring) stats.Add(new TableStat());
                else
                {
                    var stat = stats[table.Index];
                    // A layout wrapper (one cell, or one column holding tables) is unwrapped: its
                    // content is read as blocks of the enclosing container.
                    table.Mode = stat.Cells == 1 && stat.Rows == 1 || stat.Width == 1 && stat.Nested ? Mode.Unwrapped : Mode.Normal;
                    table.Width = stat.Width;
                    if (table.Mode == Mode.Normal)
                    {
                        // A table in a cell of a worksheet is text of that cell ("a | b" per row).
                        if (!stack.Any(o => o.Table is { Mode: not Mode.Unwrapped })) StartSheet(table, stat);
                        else if (sheets is not null) table.Mode = Mode.Flat;
                    }
                }
                int parent = InnermostTable();
                if (parent >= 0 && stack[parent].Table!.Mode != Mode.Flat) stack[parent].Table!.Nested = true;
            }
            var (cell, foster) = Target();
            table.ParentCell = cell;
            table.ParentBody = cell is null && foster is null;
            Push(Kind.Table, "table", table);
        }

        // Numbered in document order in both conversions, so the list that inspect returns with the
        // document names the worksheets the workbook snapshot has. A table without cells has none.
        void StartSheet(TableState table, TableStat stat)
        {
            if (stat.Cells == 0) return;
            table.Sheet = new HtmlSheet(HtmlSheets.Prefix + (Sheets.Count + 1).ToString(CultureInfo.InvariantCulture), stat.Width);
            Sheets.Add(table.Sheet);
            sheets?.Open(table.Sheet);
        }

        void TableSection()
        {
            int at = InnermostTable();
            if (at >= 0) PopAbove(at);
        }

        void StartRow()
        {
            int at = InnermostTable();
            if (at < 0) { Boundary(); return; }
            PopAbove(at);
            var table = stack[at].Table!;
            Boundary();
            Push(Kind.Row, "tr", table);
            table.Col = table.RowCells = table.CellIndex = 0;
        }

        void StartCell(string name, Dictionary<string, string> attributes)
        {
            int at = InnermostTable();
            if (at < 0) { Boundary(); return; }
            var table = stack[at].Table!;
            int row = -1;
            for (int i = stack.Count - 1; i > at; i--)
                if (stack[i].Kind == Kind.Row) { row = i; break; }
            if (row < 0) StartRow();
            else PopAbove(row);
            if (table.Mode != Mode.Flat) Boundary();
            if (++cells > MaxCells) throw Limit("has more than 3 million table cells");
            if (table.RowCells++ == 0) table.Rows++;
            table.Cells++;
            var cell = Push(Kind.Cell, name, table);
            cell.FormatMark = formats.Count;
            cell.LinkSave = link;
            link = 0;
            if (name == "th" && formats.Count < 64) { formats.Add(("th", 1)); Flags(); }
            switch (table.Mode)
            {
                case Mode.Flat:
                    // The separator waits for the next cell's content, so a cell that only holds
                    // a nested table leaves no dangling " | ".
                    if (table.CellIndex++ > 0 && paragraphLength > 0) separator = true;
                    return;
                case Mode.Unwrapped:
                    return;
            }
            int colspan = Math.Clamp(Number(attributes, "colspan") ?? 1, 1, 1000), rowspan = Math.Clamp(Number(attributes, "rowspan") ?? 1, 1, 65534);
            Covered(table);
            int start = table.Col;
            // A colspan that would overlap a cell spanning down from above stops before it.
            for (int k = 1; k < colspan; k++)
                if (start + k < table.Remaining.Count && table.Remaining[start + k] > 0) { colspan = k; break; }
            if (start + colspan > MaxColumns) throw Limit("has a table row wider than 16384 columns");
            Grow(table, start + colspan);
            if (rowspan > 1)
                for (int k = 0; k < colspan; k++)
                {
                    table.Remaining[start + k] = rowspan - 1;
                    table.Head[start + k] = k == 0;
                    table.Span[start + k] = colspan;
                }
            table.Col = start + colspan;
            if (measuring) { table.Width = Math.Max(table.Width, table.Col); return; }
            EnsureRow(table);
            if (sheets is not null) { sheets.Cell(table.SheetRow, start + 1, colspan, rowspan); return; }
            var tc = new StringBuilder("<tc>");
            if (colspan > 1 || rowspan > 1)
            {
                tc.Append("<tcPr>");
                if (colspan > 1) tc.Append("<gridSpan w:val=\"").Append(colspan).Append("\"/>");
                if (rowspan > 1) tc.Append("<vMerge w:val=\"restart\"/>");
                tc.Append("</tcPr>");
            }
            xml!.Write(tc.ToString());
            table.ChunkCells++;
            estimate += 130;
        }

        static void Grow(TableState table, int width)
        {
            while (table.Remaining.Count < width)
            {
                table.Remaining.Add(0);
                table.Head.Add(false);
                table.Span.Add(1);
            }
        }

        // Continues cells that span down from rows above at the current column.
        void Covered(TableState table)
        {
            while (table.Col < table.Remaining.Count && table.Remaining[table.Col] > 0)
                Continue(table, table.Col);
        }

        void Continue(TableState table, int at)
        {
            int span = table.Span[at];
            for (int k = at; k < at + span && k < table.Remaining.Count; k++) table.Remaining[k]--;
            table.Col = at + span;
            if (measuring) { table.Width = Math.Max(table.Width, table.Col); return; }
            EnsureRow(table);
            if (xml is null) return;
            xml.Write(span > 1 ? "<tc><tcPr><gridSpan w:val=\"" + span.ToString(CultureInfo.InvariantCulture) + "\"/><vMerge/></tcPr><p/></tc>" : "<tc><tcPr><vMerge/></tcPr><p/></tc>");
            table.ChunkCells++;
            estimate += 240;
        }

        void EndCell(Open cell)
        {
            formats.RemoveRange(cell.FormatMark, formats.Count - cell.FormatMark);
            Flags();
            link = cell.LinkSave;
            if (sheets is not null && cell.Table!.Sheet is not null) sheets.EndCell();
            if (xml is null || cell.Table!.Mode != Mode.Normal) return;
            if (!cell.Wrote) { xml.Write("<p/>"); estimate += 110; }
            xml.Write("</tc>");
        }

        // Ends a row: cells spanning down into it are continued and the row is padded to the
        // table's grid width with one empty cell per gap, so ragged rows line up.
        void EndRow(TableState table)
        {
            if (table.Mode == Mode.Flat) return;
            if (table.Mode == Mode.Unwrapped) return;
            int head = -1;
            for (int c = table.Col; c < table.Remaining.Count; c++)
                if (table.Remaining[c] > 0 && table.Head[c]) { head = c; break; }
            if (measuring)
            {
                while (head >= 0)
                {
                    Continue(table, head);
                    head = -1;
                    for (int c = table.Col; c < table.Remaining.Count; c++)
                        if (table.Remaining[c] > 0 && table.Head[c]) { head = c; break; }
                }
                return;
            }
            if (!table.RowXml && head < 0) return;
            while (table.Col < table.Width)
            {
                int c = table.Col;
                if (c < table.Remaining.Count && table.Remaining[c] > 0 && table.Head[c]) { Continue(table, c); continue; }
                int next = c + 1;
                while (next < table.Width && !(next < table.Remaining.Count && table.Remaining[next] > 0 && table.Head[next])) next++;
                EnsureRow(table);
                xml?.Write(next - c > 1 ? "<tc><tcPr><gridSpan w:val=\"" + (next - c).ToString(CultureInfo.InvariantCulture) + "\"/></tcPr><p/></tc>" : "<tc><p/></tc>");
                table.ChunkCells++;
                estimate += 240;
                table.Col = next;
            }
            xml?.Write("</tr>");
            if (sheets is not null && table.Sheet is not null) sheets.EndRow();
            table.RowXml = false;
            if (table.Fostered.Count > 0)
            {
                CloseTableXml(table);
                foreach (string paragraph in table.Fostered) WriteBeside(table, paragraph);
                table.Fostered.Clear();
            }
        }

        void EnsureRow(TableState table)
        {
            if (table.RowXml) return;
            table.SheetRow++;
            if (sheets is not null)
            {
                sheets.Row(table.SheetRow);
                table.RowXml = true;
                return;
            }
            if (table.XmlOpen && (table.ChunkRows >= ChunkRows || table.ChunkCells >= ChunkCells || estimate - table.ChunkEstimate >= ChunkJsonBytes))
                CloseTableXml(table);
            if (!table.XmlOpen)
            {
                xml!.Write("<tbl>");
                table.XmlOpen = true;
                table.ChunkRows = table.ChunkCells = 0;
                table.ChunkEstimate = estimate;
                Tables++;
                if (table.ParentCell is not null) table.ParentCell.Wrote = true;
                else if (table.ParentBody) BodyBlock();
            }
            xml!.Write("<tr>");
            table.RowXml = true;
            table.ChunkRows++;
            estimate += 60;
        }

        void CloseTableXml(TableState table)
        {
            if (!table.XmlOpen) return;
            xml!.Write("</tbl>");
            table.XmlOpen = false;
        }

        void EndTable(TableState table)
        {
            if (measuring)
            {
                if (table.Mode != Mode.Flat)
                {
                    var stat = stats[table.Index];
                    stat.Width = table.Width;
                    stat.Rows = table.Rows;
                    stat.Cells = table.Cells;
                    stat.Nested = table.Nested;
                }
                return;
            }
            if (table.Mode != Mode.Normal) return;
            if (table.Sheet is not null) table.Sheet.Rows = table.SheetRow;
            if (sheets is not null)
            {
                if (table.Sheet is not null) sheets.Close(table.Sheet);
                return;
            }
            CloseTableXml(table);
            foreach (string paragraph in table.Fostered) WriteBeside(table, paragraph);
            table.Fostered.Clear();
        }
    }
}
