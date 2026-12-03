using System.IO.Compression;
using System.Text;

namespace Folira;

// Hand-built packages with the structures Microsoft Word writes (rsid/paraId attributes,
// mc:Ignorable, proofErr, rendered page breaks, _GoBack/_Toc bookmarks, a TOC field
// spanning paragraphs, notes, comments with their extended parts, a content control
// with its glossary, a text box in mc:AlternateContent, tracked revisions, two sections,
// header/footer with a complex PAGE field, stylesWithEffects, custom XML and custom
// properties). Direct-only verification uses them so it covers Word-saved structure
// without starting Word. Blocks are listed so tests can address them by number.
internal static class WordSyntheticFixtures
{
    internal const string Ns =
        "xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\" "
        + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
        + "xmlns:o=\"urn:schemas-microsoft-com:office:office\" "
        + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        + "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" "
        + "xmlns:v=\"urn:schemas-microsoft-com:vml\" "
        + "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" "
        + "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
        + "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" "
        + "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
        + "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" "
        + "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" "
        + "xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\" "
        + "xmlns:w16cex=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\" "
        + "xmlns:w16du=\"http://schemas.microsoft.com/office/word/2023/wordml/word16du\" "
        + "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" "
        + "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" "
        + "mc:Ignorable=\"w14 w15 w16cid w16cex w16du wp14\"";

    // 1-based body block numbers of the Word-like document.
    internal const int Title = 1, Overview = 2, TocFirst = 3, TocSecond = 4, TocEnd = 5, Alpha = 6, Beta = 7, Notes = 8,
        Commented = 9, Revised = 10, SpanStart = 11, SpanEnd = 12, Bullet = 13, Table = 14, Picture = 15, Link = 16,
        Control = 17, TextBox = 18, SectionBreak = 19, SecondSection = 20, Details = 21, BlockCount = 21;

    internal static string P(string id, string content, string? properties = null)
        => $"<w:p w14:paraId=\"{id}\" w14:textId=\"77777777\" w:rsidR=\"00A1B2C3\" w:rsidRDefault=\"00A1B2C3\" w:rsidP=\"00A1B2C3\">"
            + (properties is null ? "" : "<w:pPr>" + properties + "</w:pPr>") + content + "</w:p>";

    internal static string R(string text, string? properties = null)
        => "<w:r>" + (properties is null ? "" : "<w:rPr>" + properties + "</w:rPr>") + $"<w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    const string Sections = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/><w:cols w:space=\"720\"/><w:docGrid w:linePitch=\"360\"/>";
    const string HeaderFooter = "<w:headerReference w:type=\"default\" r:id=\"rId20\"/><w:footerReference w:type=\"default\" r:id=\"rId21\"/>";

    static string TocEntry(string id, string style, string anchor, string text, bool begin)
        => P(id, (begin ? "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-2\" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" : "")
            + $"<w:hyperlink w:anchor=\"{anchor}\" w:history=\"1\">" + R(text, "<w:noProof/>") + "<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:tab/></w:r>"
            + $"<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:instrText xml:space=\"preserve\"> PAGEREF {anchor} \\h </w:instrText></w:r>"
            + "<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:fldChar w:fldCharType=\"separate\"/></w:r>" + R("1", "<w:noProof/><w:webHidden/>")
            + "<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:fldChar w:fldCharType=\"end\"/></w:r></w:hyperlink>",
            $"<w:pStyle w:val=\"{style}\"/><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9350\"/></w:tabs><w:rPr><w:noProof/></w:rPr>");

    internal static readonly string[] BodyBlocks =
    [
        P("10000001", R("Synthetic Word-like fixture"), "<w:pStyle w:val=\"Title\"/>"),
        P("10000002", "<w:bookmarkStart w:id=\"0\" w:name=\"_Toc100\"/>" + R("Overview") + "<w:bookmarkEnd w:id=\"0\"/>", "<w:pStyle w:val=\"Heading1\"/>"),
        TocEntry("10000003", "TOC1", "_Toc100", "Overview", true),
        TocEntry("10000004", "TOC2", "_Toc101", "Details", false),
        P("10000005", "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"),
        P("10000006", R("Alpha paragraph with ") + "<w:proofErr w:type=\"spellStart\"/>" + R("teh") + "<w:proofErr w:type=\"spellEnd\"/>"
            + "<w:bookmarkStart w:id=\"1\" w:name=\"_GoBack\"/><w:bookmarkEnd w:id=\"1\"/><w:r><w:lastRenderedPageBreak/><w:t xml:space=\"preserve\"> misspelled word.</w:t></w:r>"),
        P("10000007", R("Beta paragraph ") + R("for targeted edits.", "<w:b/><w:color w:val=\"C00000\"/>"), "<w:jc w:val=\"center\"/>"),
        P("10000008", R("Gamma paragraph with notes.") + "<w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>"
            + "<w:r><w:rPr><w:rStyle w:val=\"EndnoteReference\"/></w:rPr><w:endnoteReference w:id=\"1\"/></w:r>"),
        P("10000009", "<w:commentRangeStart w:id=\"0\"/>" + R("Delta paragraph with a comment.") + "<w:commentRangeEnd w:id=\"0\"/>"
            + "<w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:commentReference w:id=\"0\"/></w:r>"),
        P("1000000A", R("Epsilon ") + "<w:del w:id=\"2\" w:author=\"Synthetic Reviewer\" w:date=\"2026-12-01T10:00:00Z\"><w:r><w:delText>removed </w:delText></w:r></w:del>"
            + "<w:ins w:id=\"3\" w:author=\"Synthetic Reviewer\" w:date=\"2026-12-01T10:05:00Z\">" + R("added ") + "</w:ins>" + R("paragraph with revisions.")),
        P("1000000B", "<w:bookmarkStart w:id=\"5\" w:name=\"SpanMark\"/>" + R("Range start paragraph.")),
        P("1000000C", R("Range end paragraph.") + "<w:bookmarkEnd w:id=\"5\"/>"),
        P("1000000D", R("Bullet item"), "<w:pStyle w:val=\"ListParagraph\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>"),
        "<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblLook w:val=\"04A0\" w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"1\" w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/></w:tblPr>"
            + "<w:tblGrid><w:gridCol w:w=\"4680\"/><w:gridCol w:w=\"4680\"/></w:tblGrid>"
            + string.Concat(Enumerable.Range(1, 2).Select(r => $"<w:tr w:rsidR=\"00A1B2C3\" w14:paraId=\"2000000{r}\" w14:textId=\"77777777\"><w:tblPrEx><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar></w:tblPrEx>"
                + string.Concat(Enumerable.Range(1, 2).Select(c => $"<w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>" + P($"3000{r}{c}00", R($"Cell {r}-{c}"), c == 2 ? "<w:jc w:val=\"right\"/>" : null) + "</w:tc>"))
                + "</w:tr>"))
            + "</w:tbl>",
        P("1000000F", "<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" wp14:anchorId=\"04254E40\" wp14:editId=\"3D35273A\"><wp:extent cx=\"609600\" cy=\"304800\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:docPr id=\"1\" name=\"Picture 1\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>"
            + "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"1\" name=\"\"/><pic:cNvPicPr/></pic:nvPicPr>"
            + "<pic:blipFill><a:blip r:embed=\"rId10\"><a:extLst><a:ext uri=\"{28A0092B-C50C-407E-A947-70E740481C1C}\"><a14:useLocalDpi xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" val=\"0\"/></a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
            + "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"609600\" cy=\"304800\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"),
        P("10000010", R("Visit the ") + "<w:hyperlink r:id=\"rId11\" w:history=\"1\">" + R("site", "<w:rStyle w:val=\"Hyperlink\"/>") + "</w:hyperlink>"),
        "<w:sdt><w:sdtPr><w:id w:val=\"1582021277\"/><w:placeholder><w:docPart w:val=\"DefaultPlaceholder_-1854013440\"/></w:placeholder><w:text/></w:sdtPr><w:sdtContent>"
            + P("10000011", R("Content control text")) + "</w:sdtContent></w:sdt>",
        P("10000012", "<w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"114300\" distR=\"114300\" simplePos=\"0\" relativeHeight=\"251659264\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">"
            + "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>355600</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx=\"2540000\" cy=\"635000\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/><wp:docPr id=\"2\" name=\"Text Box 2\"/><wp:cNvGraphicFramePr/>"
            + "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2540000\" cy=\"635000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>"
            + "<wps:txbx><w:txbxContent>" + P("10000013", R("Text box content")) + "</w:txbxContent></wps:txbx><wps:bodyPr rot=\"0\" vert=\"horz\" wrap=\"square\" anchor=\"t\"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>"
            + "<mc:Fallback><w:pict><v:shape id=\"Text Box 2\" o:spid=\"_x0000_s1026\" type=\"#_x0000_t202\" style=\"position:absolute;width:200pt;height:50pt\"><v:textbox><w:txbxContent>" + P("10000013", R("Text box content")) + "</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>"
            + R("Zeta paragraph anchoring a text box.")),
        P("10000014", R("Section one ends here."), "<w:sectPr w:rsidR=\"00A1B2C3\">" + HeaderFooter + Sections + "</w:sectPr>"),
        P("10000015", R("Second section paragraph.")),
        P("10000016", "<w:bookmarkStart w:id=\"6\" w:name=\"_Toc101\"/>" + R("Details") + "<w:bookmarkEnd w:id=\"6\"/>", "<w:pStyle w:val=\"Heading2\"/>"),
    ];

    static string Document(IEnumerable<string> blocks)
        => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + $"<w:document {Ns}><w:body>" + string.Concat(blocks)
            + "<w:sectPr w:rsidR=\"00A1B2C3\">" + HeaderFooter + Sections + "</w:sectPr></w:body></w:document>";

    static string Xml(string root) => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + root;

    static string Style(string id, string name, string? extra = null, string type = "paragraph")
        => $"<w:style w:type=\"{type}\" w:styleId=\"{id}\"><w:name w:val=\"{name}\"/>{extra}</w:style>";

    /// <summary>Writes a Word-like package. <paramref name="trackChanges"/> turns Track Changes on in settings.</summary>
    internal static void Create(string path, bool trackChanges = false, IEnumerable<string>? blocks = null, string headerText = "Synthetic header", string footerPrefix = "Page ")
    {
        string image = path + ".pixel.png";
        WritingVerification.WriteColorFixture(image);
        byte[] png = File.ReadAllBytes(image);
        File.Delete(image);
        const string wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        var parts = new List<(string Name, byte[] Bytes)>();
        void Add(string name, string text) => parts.Add((name, Encoding.UTF8.GetBytes(text)));
        string Override(string part, string type) => $"<Override PartName=\"/{part}\" ContentType=\"{type}\"/>";
        Add("[Content_Types].xml", Xml("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
            + "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + Override("word/document.xml", wml + "document.main+xml") + Override("word/styles.xml", wml + "styles+xml")
            + Override("word/stylesWithEffects.xml", "application/vnd.ms-word.stylesWithEffects+xml") + Override("word/settings.xml", wml + "settings+xml")
            + Override("word/webSettings.xml", wml + "webSettings+xml") + Override("word/fontTable.xml", wml + "fontTable+xml")
            + Override("word/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml") + Override("word/numbering.xml", wml + "numbering+xml")
            + Override("word/footnotes.xml", wml + "footnotes+xml") + Override("word/endnotes.xml", wml + "endnotes+xml")
            + Override("word/comments.xml", wml + "comments+xml") + Override("word/commentsExtended.xml", wml + "commentsExtended+xml")
            + Override("word/commentsIds.xml", wml + "commentsIds+xml") + Override("word/commentsExtensible.xml", wml + "commentsExtensible+xml")
            + Override("word/people.xml", wml + "people+xml") + Override("word/header1.xml", wml + "header+xml") + Override("word/footer1.xml", wml + "footer+xml")
            + Override("word/glossary/document.xml", wml + "document.glossary+xml") + Override("word/glossary/styles.xml", wml + "styles+xml")
            + Override("word/glossary/settings.xml", wml + "settings+xml") + Override("word/glossary/fontTable.xml", wml + "fontTable+xml")
            + Override("word/glossary/webSettings.xml", wml + "webSettings+xml") + Override("customXml/itemProps1.xml", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")
            + Override("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml") + Override("docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml")
            + Override("docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml") + "</Types>"));
        Add("_rels/.rels", Xml("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>"
            + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>"
            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
            + "<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/></Relationships>"));
        Add("word/document.xml", Document(blocks ?? BodyBlocks));
        string Rel(string id, string type, string target, bool external = false)
            => $"<Relationship Id=\"{id}\" Type=\"{(type.Contains("://") ? type : rel + type)}\" Target=\"{target}\"{(external ? " TargetMode=\"External\"" : "")}/>";
        Add("word/_rels/document.xml.rels", Xml("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + Rel("rId1", "customXml", "../customXml/item1.xml") + Rel("rId2", "numbering", "numbering.xml") + Rel("rId3", "styles", "styles.xml")
            + Rel("rId4", "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects", "stylesWithEffects.xml")
            + Rel("rId5", "settings", "settings.xml") + Rel("rId6", "webSettings", "webSettings.xml") + Rel("rId7", "footnotes", "footnotes.xml")
            + Rel("rId8", "endnotes", "endnotes.xml") + Rel("rId9", "comments", "comments.xml") + Rel("rId10", "image", "media/image1.png")
            + Rel("rId11", "hyperlink", "https://example.invalid/word-like", true)
            + Rel("rId12", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", "commentsExtended.xml")
            + Rel("rId13", "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds", "commentsIds.xml")
            + Rel("rId14", "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible", "commentsExtensible.xml")
            + Rel("rId15", "http://schemas.microsoft.com/office/2011/relationships/people", "people.xml")
            + Rel("rId16", "fontTable", "fontTable.xml") + Rel("rId17", "glossaryDocument", "glossary/document.xml") + Rel("rId18", "theme", "theme/theme1.xml")
            + Rel("rId20", "header", "header1.xml") + Rel("rId21", "footer", "footer1.xml") + "</Relationships>"));
        string styles = "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme=\"minorHAnsi\" w:hAnsiTheme=\"minorHAnsi\"/><w:sz w:val=\"24\"/><w:lang w:val=\"en-US\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after=\"160\" w:line=\"278\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
            + "<w:latentStyles w:defLockedState=\"0\" w:defUIPriority=\"99\" w:defSemiHidden=\"0\" w:defUnhideWhenUsed=\"0\" w:defQFormat=\"0\" w:count=\"376\"><w:lsdException w:name=\"Normal\" w:uiPriority=\"0\" w:qFormat=\"1\"/></w:latentStyles>"
            + Style("Normal", "Normal").Replace("w:styleId", "w:default=\"1\" w:styleId") + Style("Title", "Title", "<w:basedOn w:val=\"Normal\"/><w:rPr><w:sz w:val=\"56\"/></w:rPr>")
            + Style("Heading1", "heading 1", "<w:basedOn w:val=\"Normal\"/><w:pPr><w:keepNext/><w:outlineLvl w:val=\"0\"/></w:pPr>")
            + Style("Heading2", "heading 2", "<w:basedOn w:val=\"Normal\"/><w:pPr><w:keepNext/><w:outlineLvl w:val=\"1\"/></w:pPr>")
            + Style("TOC1", "toc 1", "<w:basedOn w:val=\"Normal\"/>") + Style("TOC2", "toc 2", "<w:basedOn w:val=\"Normal\"/>")
            + Style("ListParagraph", "List Paragraph", "<w:basedOn w:val=\"Normal\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr>")
            + Style("Hyperlink", "Hyperlink", "<w:rPr><w:color w:val=\"0563C1\"/><w:u w:val=\"single\"/></w:rPr>", "character")
            + Style("TableGrid", "Table Grid", null, "table");
        string stylesRoot = $"<w:styles {Ns}>{styles}</w:styles>";
        Add("word/styles.xml", Xml(stylesRoot));
        Add("word/stylesWithEffects.xml", Xml(stylesRoot));
        Add("word/settings.xml", Xml($"<w:settings {Ns}><w:zoom w:percent=\"100\"/>" + (trackChanges ? "<w:trackRevisions/>" : "")
            + "<w:proofState w:spelling=\"clean\" w:grammar=\"clean\"/><w:defaultTabStop w:val=\"720\"/><w:characterSpacingControl w:val=\"doNotCompress\"/>"
            + "<w:footnotePr><w:footnote w:id=\"-1\"/><w:footnote w:id=\"0\"/></w:footnotePr><w:endnotePr><w:endnote w:id=\"-1\"/><w:endnote w:id=\"0\"/></w:endnotePr>"
            + "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat>"
            + "<w:rsids><w:rsidRoot w:val=\"00A1B2C3\"/><w:rsid w:val=\"00A1B2C3\"/></w:rsids><m:mathPr><m:mathFont m:val=\"Cambria Math\"/></m:mathPr>"
            + "<w:themeFontLang w:val=\"en-US\"/><w:decimalSymbol w:val=\".\"/><w:listSeparator w:val=\",\"/><w14:docId w14:val=\"1A2B3C4D\"/><w15:docId w15:val=\"{00000000-0000-0000-0000-000000000001}\"/></w:settings>"));
        Add("word/webSettings.xml", Xml($"<w:webSettings {Ns}><w:optimizeForBrowser/><w:allowPNG/></w:webSettings>"));
        Add("word/fontTable.xml", Xml($"<w:fonts {Ns}><w:font w:name=\"Aptos\"><w:panose1 w:val=\"020B0004020202020204\"/><w:charset w:val=\"00\"/><w:family w:val=\"swiss\"/><w:pitch w:val=\"variable\"/></w:font></w:fonts>"));
        Add("word/theme/theme1.xml", Xml("<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office Theme\"><a:themeElements><a:clrScheme name=\"Office\"/><a:fontScheme name=\"Office\"/><a:fmtScheme name=\"Office\"/></a:themeElements></a:theme>"));
        Add("word/numbering.xml", Xml($"<w:numbering {Ns}><w:abstractNum w:abstractNumId=\"0\" w15:restartNumberingAfterBreak=\"0\"><w:nsid w:val=\"12345678\"/><w:multiLevelType w:val=\"hybridMultilevel\"/>"
            + "<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"bullet\"/><w:lvlText w:val=\"\u2022\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:numIdMacAtCleanup w:val=\"1\"/></w:numbering>"));
        string Separators(string kind) => $"<w:{kind} w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}><w:{kind} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>";
        Add("word/footnotes.xml", Xml($"<w:footnotes {Ns}>{Separators("footnote")}<w:footnote w:id=\"1\"><w:p><w:r><w:footnoteRef/></w:r>{R(" Synthetic footnote.")}</w:p></w:footnote></w:footnotes>"));
        Add("word/endnotes.xml", Xml($"<w:endnotes {Ns}>{Separators("endnote")}<w:endnote w:id=\"1\"><w:p><w:r><w:endnoteRef/></w:r>{R(" Synthetic endnote.")}</w:p></w:endnote></w:endnotes>"));
        Add("word/comments.xml", Xml($"<w:comments {Ns}><w:comment w:id=\"0\" w:author=\"Synthetic Reviewer\" w:date=\"2026-12-01T10:00:00Z\" w:initials=\"SR\"><w:p w14:paraId=\"40000001\" w14:textId=\"77777777\"><w:r><w:annotationRef/></w:r>{R("Synthetic comment.")}</w:p></w:comment></w:comments>"));
        Add("word/commentsExtended.xml", Xml($"<w15:commentsEx {Ns}><w15:commentEx w15:paraId=\"40000001\" w15:done=\"0\"/></w15:commentsEx>"));
        Add("word/commentsIds.xml", Xml($"<w16cid:commentsIds {Ns}><w16cid:commentId w16cid:paraId=\"40000001\" w16cid:durableId=\"5A0B0C0D\"/></w16cid:commentsIds>"));
        Add("word/commentsExtensible.xml", Xml($"<w16cex:commentsExtensible {Ns}><w16cex:commentExtensible w16cex:durableId=\"5A0B0C0D\" w16cex:dateUtc=\"2026-12-01T10:00:00Z\"/></w16cex:commentsExtensible>"));
        Add("word/people.xml", Xml($"<w15:people {Ns}><w15:person w15:author=\"Synthetic Reviewer\"><w15:presenceInfo w15:providerId=\"None\" w15:userId=\"Synthetic Reviewer\"/></w15:person></w15:people>"));
        Add("word/header1.xml", Xml($"<w:hdr {Ns}>" + P("50000001", R(headerText), "<w:pStyle w:val=\"Header\"/>") + "</w:hdr>"));
        Add("word/footer1.xml", Xml($"<w:ftr {Ns}>" + P("50000002", R(footerPrefix) + "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE   \\* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
            + R("1", "<w:noProof/>") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", "<w:pStyle w:val=\"Footer\"/>") + "</w:ftr>"));
        parts.Add(("word/media/image1.png", png));
        Add("word/glossary/document.xml", Xml($"<w:glossaryDocument {Ns}><w:docParts><w:docPart><w:docPartPr><w:name w:val=\"DefaultPlaceholder_-1854013440\"/><w:category><w:name w:val=\"General\"/><w:gallery w:val=\"placeholder\"/></w:category><w:types><w:type w:val=\"bbPlcHdr\"/></w:types><w:behaviors><w:behavior w:val=\"content\"/></w:behaviors><w:guid w:val=\"{{00000000-0000-0000-0000-000000000002}}\"/></w:docPartPr>"
            + "<w:docPartBody><w:p><w:r><w:rPr><w:rStyle w:val=\"PlaceholderText\"/></w:rPr><w:t>Click or tap here to enter text.</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>"));
        Add("word/glossary/_rels/document.xml.rels", Xml("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + Rel("rId1", "styles", "styles.xml") + Rel("rId2", "settings", "settings.xml") + Rel("rId3", "webSettings", "webSettings.xml") + Rel("rId4", "fontTable", "fontTable.xml") + "</Relationships>"));
        Add("word/glossary/styles.xml", Xml(stylesRoot));
        Add("word/glossary/settings.xml", Xml($"<w:settings {Ns}><w:defaultTabStop w:val=\"720\"/></w:settings>"));
        Add("word/glossary/webSettings.xml", Xml($"<w:webSettings {Ns}/>"));
        Add("word/glossary/fontTable.xml", Xml($"<w:fonts {Ns}/>"));
        Add("customXml/item1.xml", Xml("<b:Sources xmlns:b=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\" SelectedStyle=\"\\APASixthEditionOfficeOnline.xsl\" StyleName=\"APA\" Version=\"6\"/>"));
        Add("customXml/itemProps1.xml", Xml("<ds:datastoreItem ds:itemID=\"{00000000-0000-0000-0000-000000000003}\" xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"><ds:schemaRefs><ds:schemaRef ds:uri=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\"/></ds:schemaRefs></ds:datastoreItem>"));
        Add("customXml/_rels/item1.xml.rels", Xml("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + Rel("rId1", "customXmlProps", "itemProps1.xml") + "</Relationships>"));
        Add("docProps/core.xml", Xml("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><dc:title>Synthetic</dc:title><dc:creator>Folira</dc:creator><dcterms:created xsi:type=\"dcterms:W3CDTF\">2026-12-01T10:00:00Z</dcterms:created></cp:coreProperties>"));
        Add("docProps/app.xml", Xml("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Template>Normal.dotm</Template><Application>Microsoft Office Word</Application><DocSecurity>0</DocSecurity></Properties>"));
        Add("docProps/custom.xml", Xml("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Synthetic\"><vt:lpwstr>yes</vt:lpwstr></property></Properties>"));
        using var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create);
        foreach (var (name, bytes) in parts)
        {
            using var entry = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
            entry.Write(bytes);
        }
    }
}
