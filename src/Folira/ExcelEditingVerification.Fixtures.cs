using System.IO.Compression;
using System.Security;
using System.Text;

namespace Folira;

// Hand-built packages with the structures Excel writes when it saves a workbook: theme,
// shared strings with counts, calcChain, core/app/custom document properties, styles with
// dxfs/cellStyles/extLst, mc:Ignorable namespaces, sheetPr, frozen panes, x14ac row
// attributes, merged cells, conditional formats, data validations (including an x14 one),
// hyperlinks, print settings, a legacy note, a table with a totals row, defined names and
// a chart on another sheet. All content is synthetic.
public static partial class ExcelEditingVerification
{
    const string SNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string PNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    const string X14ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
    const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    const string Xr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    const string Type = "application/vnd.openxmlformats-officedocument.";

    static readonly string[] sharedTexts =
    [
        "Key", "Name", "Amount", "Date", "Status", "Double", "ITEM-1", "Name 1", "Open", "ITEM-2", "Name 2", "Closed",
        "ITEM-3", "Name 3", "ITEM-4", "Name 4", "ITEM-5", "Name 5", "Merged", "Code", "Qty", "Price", "C2", "C3", "C4", "Total"
    ];

    // Package parts as text (binary parts as base64 under a "base64:" prefix).
    internal sealed class Parts : Dictionary<string, string>
    {
        public Parts() : base(StringComparer.Ordinal) { }
        public readonly List<(string Part, string ContentType)> Overrides = [];
        public readonly List<(string Extension, string ContentType)> Defaults = [];

        public void Add(string part, string xml, string? contentType)
        {
            this[part] = xml;
            if (contentType is not null)
                Overrides.Add(("/" + part, contentType));
        }

        public void Write(string path)
        {
            var types = new StringBuilder($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            foreach (var (extension, contentType) in Defaults)
                types.Append($"<Default Extension=\"{extension}\" ContentType=\"{contentType}\"/>");
            foreach (var (part, contentType) in Overrides)
                types.Append($"<Override PartName=\"{part}\" ContentType=\"{contentType}\"/>");
            types.Append("</Types>");
            using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
            void Entry(string name, byte[] bytes)
            {
                using var stream = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
                stream.Write(bytes);
            }
            Entry("[Content_Types].xml", Encoding.UTF8.GetBytes(types.ToString()));
            foreach (var (name, content) in this)
                Entry(name, content.StartsWith("base64:", StringComparison.Ordinal) ? Convert.FromBase64String(content[7..]) : Encoding.UTF8.GetBytes(content));
        }
    }

    static string Xml(string body) => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" + body;

    static string Rels(params (string Id, string Type, string Target, bool External)[] relationships)
        => Xml($"<Relationships xmlns=\"{PNs}\">" + string.Concat(relationships.Select(r =>
            $"<Relationship Id=\"{r.Id}\" Type=\"{r.Type}\" Target=\"{SecurityElement.Escape(r.Target)}\"{(r.External ? " TargetMode=\"External\"" : "")}/>")) + "</Relationships>");

    static (string, string, string, bool) Rel(string id, string type, string target, bool external = false)
        => (id, type.Contains("://", StringComparison.Ordinal) ? type : RNs + "/" + type, target, external);

    static string SharedCell(string address, string text, int? style = null)
        => $"<c r=\"{address}\"{(style is null ? "" : $" s=\"{style}\"")} t=\"s\"><v>{Array.IndexOf(sharedTexts, text)}</v></c>";

    static string NumberCell(string address, double value, int? style = null)
        => $"<c r=\"{address}\"{(style is null ? "" : $" s=\"{style}\"")}><v>{value.ToString(System.Globalization.CultureInfo.InvariantCulture)}</v></c>";

    static string FormulaCell(string address, string? attributes, string text, double cache)
        => $"<c r=\"{address}\"><f{(attributes is null ? "" : " " + attributes)}>{SecurityElement.Escape(text)}</f><v>{cache.ToString(System.Globalization.CultureInfo.InvariantCulture)}</v></c>";

    static string Row(int row, string cells, string? extra = null)
        => $"<row r=\"{row}\" spans=\"1:9\"{(extra is null ? "" : " " + extra)} x14ac:dyDescent=\"0.25\">{cells}</row>";

    // formulas=false builds a formula-free variant usable without native recalculation.
    internal static Parts RichWorkbook(bool formulas)
    {
        var parts = new Parts();
        parts.Defaults.Add(("bin", Type + "spreadsheetml.printerSettings"));
        parts.Defaults.Add(("rels", "application/vnd.openxmlformats-package.relationships+xml"));
        parts.Defaults.Add(("xml", "application/xml"));
        parts.Defaults.Add(("vml", Type + "vmlDrawing"));
        parts.Add("_rels/.rels", Rels(
            Rel("rId3", "extended-properties", "docProps/app.xml"),
            Rel("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"),
            Rel("rId1", "officeDocument", "xl/workbook.xml"),
            Rel("rId4", "custom-properties", "docProps/custom.xml")), null);
        parts.Add("xl/workbook.xml", Xml(
            $"<workbook xmlns=\"{SNs}\" xmlns:r=\"{RNs}\" xmlns:mc=\"{Mc}\" mc:Ignorable=\"x15 xr xr6 xr10 xr2\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\" xmlns:xr=\"{Xr}\" xmlns:xr6=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision6\" xmlns:xr10=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision10\" xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\">" +
            "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"30625\"/><workbookPr defaultThemeVersion=\"202300\"/>" +
            $"<mc:AlternateContent xmlns:mc=\"{Mc}\"><mc:Choice Requires=\"x15\"><x15ac:absPath url=\"C:\\Synthetic\\\" xmlns:x15ac=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac\"/></mc:Choice></mc:AlternateContent>" +
            "<xr:revisionPtr revIDLastSave=\"0\" documentId=\"8_{00000000-0000-0000-0000-000000000001}\" xr6:coauthVersionLast=\"47\" xr6:coauthVersionMax=\"47\" xr10:uidLastSave=\"{00000000-0000-0000-0000-000000000000}\"/>" +
            "<bookViews><workbookView xWindow=\"0\" yWindow=\"0\" windowWidth=\"28800\" windowHeight=\"15000\" xr2:uid=\"{00000000-0000-0000-0000-000000000002}\"/></bookViews>" +
            "<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"Table\" sheetId=\"2\" r:id=\"rId2\"/><sheet name=\"Charts\" sheetId=\"3\" r:id=\"rId3\"/></sheets>" +
            "<definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Data!$A$1:$F$6</definedName><definedName name=\"Amounts\">Data!$C$2:$C$6</definedName></definedNames>" +
            "<calcPr calcId=\"191029\"/>" +
            "<extLst><ext uri=\"{140A7094-0E35-4892-8432-C4D2E57EDEB5}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:workbookPr chartTrackingRefBase=\"1\"/></ext></extLst></workbook>"),
            Type + "spreadsheetml.sheet.main+xml");
        var workbookRelationships = new List<(string, string, string, bool)>
        {
            Rel("rId3", "worksheet", "worksheets/sheet3.xml"), Rel("rId2", "worksheet", "worksheets/sheet2.xml"),
            Rel("rId1", "worksheet", "worksheets/sheet1.xml"), Rel("rId6", "sharedStrings", "sharedStrings.xml"),
            Rel("rId5", "styles", "styles.xml"), Rel("rId4", "theme", "theme/theme1.xml")
        };
        if (formulas)
            workbookRelationships.Insert(1, Rel("rId7", "calcChain", "calcChain.xml"));
        parts.Add("xl/_rels/workbook.xml.rels", Rels([.. workbookRelationships]), null);

        // Data: shared strings, number formats, a fill-down shared formula, merged cells,
        // conditional formats, validations, a hyperlink, print settings and a note.
        var rows = new StringBuilder();
        rows.Append(Row(1, string.Concat(new[] { "Key", "Name", "Amount", "Date", "Status", "Double" }.Select((h, i) => SharedCell(ReadingPackage.Column(i + 1) + "1", h, 3))) +
            SharedCell("H1", "Merged", 3) + "<c r=\"I1\" s=\"3\"/>"));
        for (int r = 2; r <= 6; r++)
        {
            string cells = SharedCell("A" + r, "ITEM-" + (r - 1)) + SharedCell("B" + r, "Name " + (r - 1)) + NumberCell("C" + r, 10 * (r - 1), 2) +
                NumberCell("D" + r, 46000 + r, 1) + SharedCell("E" + r, r % 2 == 1 ? "Open" : "Closed");
            if (formulas)
                cells += FormulaCell("F" + r, r == 2 ? "t=\"shared\" ref=\"F2:F6\" si=\"0\"" : "t=\"shared\" si=\"0\"", r == 2 ? "C2*2" : "", 20 * (r - 1)).Replace("<f t=\"shared\" si=\"0\"></f>", "<f t=\"shared\" si=\"0\"/>") +
                    (r == 2 ? FormulaCell("G2", null, "SUM(C2:C6)", 150) : "");
            rows.Append(Row(r, cells, r == 3 ? "ht=\"30\" customHeight=\"1\"" : null));
        }
        parts.Add("xl/worksheets/sheet1.xml", Xml(
            $"<worksheet xmlns=\"{SNs}\" xmlns:r=\"{RNs}\" xmlns:mc=\"{Mc}\" mc:Ignorable=\"x14ac xr xr2 xr3\" xmlns:x14ac=\"{X14ac}\" xmlns:xr=\"{Xr}\" xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\" xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\" xr:uid=\"{{00000000-0000-0000-0000-000000000011}}\">" +
            "<sheetPr><tabColor rgb=\"FF00B050\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr><dimension ref=\"A1:I6\"/>" +
            "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>" +
            "<sheetFormatPr defaultRowHeight=\"15\" x14ac:dyDescent=\"0.25\"/><cols><col min=\"2\" max=\"2\" width=\"24.7109375\" customWidth=\"1\"/><col min=\"4\" max=\"4\" width=\"10.7109375\" bestFit=\"1\" customWidth=\"1\"/></cols>" +
            $"<sheetData>{rows}</sheetData>" +
            "<mergeCells count=\"1\"><mergeCell ref=\"H1:I1\"/></mergeCells>" +
            "<conditionalFormatting sqref=\"C2:C6\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>20</formula></cfRule></conditionalFormatting>" +
            "<conditionalFormatting sqref=\"D2:D6\"><cfRule type=\"colorScale\" priority=\"2\"><colorScale><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"FFF8696B\"/><color rgb=\"FF63BE7B\"/></colorScale></cfRule></conditionalFormatting>" +
            "<dataValidations count=\"2\"><dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"E2:E6\" xr:uid=\"{00000000-0000-0000-0000-000000000021}\"><formula1>\"Open,Closed\"</formula1></dataValidation>" +
            "<dataValidation type=\"whole\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"C2:C6\" xr:uid=\"{00000000-0000-0000-0000-000000000022}\"><formula1>0</formula1><formula2>1000</formula2></dataValidation></dataValidations>" +
            "<hyperlinks><hyperlink ref=\"B2\" r:id=\"rId1\" display=\"https://example.invalid/item-1\" xr:uid=\"{00000000-0000-0000-0000-000000000031}\"/></hyperlinks>" +
            "<printOptions gridLines=\"1\"/><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/><pageSetup paperSize=\"9\" orientation=\"landscape\" r:id=\"rId2\"/>" +
            "<headerFooter><oddFooter>Page &amp;P</oddFooter></headerFooter><legacyDrawing r:id=\"rId3\"/>" +
            $"<extLst><ext uri=\"{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}\" xmlns:x14=\"{X14}\"><x14:dataValidations count=\"1\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" xr:uid=\"{{00000000-0000-0000-0000-000000000023}}\"><x14:formula1><xm:f>Table!$A$2:$A$4</xm:f></x14:formula1><xm:sqref>J2:J6</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>"),
            Type + "spreadsheetml.worksheet+xml");
        parts.Add("xl/worksheets/_rels/sheet1.xml.rels", Rels(
            Rel("rId3", "vmlDrawing", "../drawings/vmlDrawing1.vml"), Rel("rId2", "printerSettings", "../printerSettings/printerSettings1.bin"),
            Rel("rId1", "hyperlink", "https://example.invalid/item-1", true), Rel("rId4", "comments", "../comments1.xml")), null);
        parts.Add("xl/printerSettings/printerSettings1.bin", "base64:" + Convert.ToBase64String(DeviceMode()), null);
        parts.Add("xl/comments1.xml", Xml($"<comments xmlns=\"{SNs}\" xmlns:mc=\"{Mc}\" mc:Ignorable=\"xr\" xmlns:xr=\"{Xr}\"><authors><author>Synthetic</author></authors><commentList><comment ref=\"A3\" authorId=\"0\" shapeId=\"0\" xr:uid=\"{{00000000-0000-0000-0000-000000000041}}\"><text><r><rPr><b/><sz val=\"9\"/><color indexed=\"81\"/><rFont val=\"Tahoma\"/><family val=\"2\"/></rPr><t>Synthetic note</t></r></text></comment></commentList></comments>"),
            Type + "spreadsheetml.comments+xml");
        parts.Add("xl/drawings/vmlDrawing1.vml",
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">" +
            "<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>" +
            "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>" +
            "<v:shape id=\"_x0000_s1025\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">" +
            "<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox>" +
            "<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 1, 2, 3, 15, 5, 2</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>", null);

        // Table with a totals row.
        string totals = formulas ? FormulaCell("C5", null, "SUBTOTAL(109,Lines[Price])", 13.5) : "";
        parts.Add("xl/worksheets/sheet2.xml", Xml(
            $"<worksheet xmlns=\"{SNs}\" xmlns:r=\"{RNs}\" xmlns:mc=\"{Mc}\" mc:Ignorable=\"x14ac xr\" xmlns:x14ac=\"{X14ac}\" xmlns:xr=\"{Xr}\" xr:uid=\"{{00000000-0000-0000-0000-000000000012}}\">" +
            "<dimension ref=\"A1:C5\"/><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\" x14ac:dyDescent=\"0.25\"/><sheetData>" +
            Row(1, SharedCell("A1", "Code") + SharedCell("B1", "Qty") + SharedCell("C1", "Price")).Replace("1:9", "1:3") +
            string.Concat(Enumerable.Range(2, 3).Select(r => Row(r, SharedCell("A" + r, "C" + r) + NumberCell("B" + r, r) + NumberCell("C" + r, r * 1.5)).Replace("1:9", "1:3"))) +
            Row(5, SharedCell("A5", "Total") + totals).Replace("1:9", "1:3") +
            "</sheetData><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/><tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>"),
            Type + "spreadsheetml.worksheet+xml");
        parts.Add("xl/worksheets/_rels/sheet2.xml.rels", Rels(Rel("rId1", "table", "../tables/table1.xml")), null);
        parts.Add("xl/tables/table1.xml", Xml(
            $"<table xmlns=\"{SNs}\" xmlns:mc=\"{Mc}\" mc:Ignorable=\"xr xr3\" xmlns:xr=\"{Xr}\" xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\" id=\"1\" xr:uid=\"{{00000000-0000-0000-0000-000000000051}}\" name=\"Lines\" displayName=\"Lines\" ref=\"A1:C5\" totalsRowCount=\"1\">" +
            "<autoFilter ref=\"A1:C4\" xr:uid=\"{00000000-0000-0000-0000-000000000051}\"/><tableColumns count=\"3\">" +
            "<tableColumn id=\"1\" xr3:uid=\"{00000000-0000-0000-0000-000000000052}\" name=\"Code\" totalsRowLabel=\"Total\"/><tableColumn id=\"2\" xr3:uid=\"{00000000-0000-0000-0000-000000000053}\" name=\"Qty\"/>" +
            $"<tableColumn id=\"3\" xr3:uid=\"{{00000000-0000-0000-0000-000000000054}}\" name=\"Price\"{(formulas ? " totalsRowFunction=\"sum\"" : "")}/></tableColumns>" +
            "<tableStyleInfo name=\"TableStyleMedium2\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\"/></table>"),
            Type + "spreadsheetml.table+xml");

        // A chart on another worksheet, referencing Data.
        parts.Add("xl/worksheets/sheet3.xml", Xml(
            $"<worksheet xmlns=\"{SNs}\" xmlns:r=\"{RNs}\"><dimension ref=\"A1\"/><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/><sheetData/>" +
            "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/><drawing r:id=\"rId1\"/></worksheet>"),
            Type + "spreadsheetml.worksheet+xml");
        parts.Add("xl/worksheets/_rels/sheet3.xml.rels", Rels(Rel("rId1", "drawing", "../drawings/drawing1.xml")), null);
        parts.Add("xl/drawings/drawing1.xml", Xml(
            "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><xdr:twoCellAnchor editAs=\"oneCell\">" +
            "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Chart 1\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>" +
            $"<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"{RNs}\" r:id=\"rId1\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"),
            Type + "drawing+xml");
        parts.Add("xl/drawings/_rels/drawing1.xml.rels", Rels(Rel("rId1", "chart", "../charts/chart1.xml")), null);
        parts.Add("xl/charts/chart1.xml", Xml(
            $"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"{RNs}\"><c:roundedCorners val=\"0\"/><c:chart><c:autoTitleDeleted val=\"1\"/><c:plotArea><c:layout/>" +
            "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>" +
            "<c:cat><c:strRef><c:f>Data!$A$2:$A$6</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$C$2:$C$6</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"5\"/>" +
            string.Concat(Enumerable.Range(0, 5).Select(i => $"<c:pt idx=\"{i}\"><c:v>{10 * (i + 1)}</c:v></c:pt>")) + "</c:numCache></c:numRef></c:val></c:ser>" +
            "<c:gapWidth val=\"150\"/><c:axId val=\"1001\"/><c:axId val=\"1002\"/></c:barChart>" +
            "<c:catAx><c:axId val=\"1001\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"1002\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/></c:catAx>" +
            "<c:valAx><c:axId val=\"1002\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/><c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:crossAx val=\"1001\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"between\"/></c:valAx>" +
            "</c:plotArea><c:plotVisOnly val=\"1\"/></c:chart></c:chartSpace>"),
            Type + "drawingml.chart+xml");

        int references = new[] { "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml" }.Sum(p => parts[p].Split("t=\"s\"").Length - 1);
        parts.Add("xl/theme/theme1.xml", Xml(Theme()), Type + "theme+xml");
        parts.Add("xl/styles.xml", Xml(
            $"<styleSheet xmlns=\"{SNs}\" xmlns:mc=\"{Mc}\" mc:Ignorable=\"x14ac x16r2 xr\" xmlns:x14ac=\"{X14ac}\" xmlns:x16r2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/02/main\" xmlns:xr=\"{Xr}\">" +
            "<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"yyyy\\-mm\\-dd\"/></numFmts>" +
            "<fonts count=\"2\" x14ac:knownFonts=\"1\"><font><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></font><font><b/><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></font></fonts>" +
            "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
            "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
            "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
            "<cellXfs count=\"4\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
            "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/></cellXfs>" +
            "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>" +
            "<dxfs count=\"1\"><dxf><font><color rgb=\"FF9C0006\"/></font><fill><patternFill><bgColor rgb=\"FFFFC7CE\"/></patternFill></fill></dxf></dxfs>" +
            "<tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleLight16\"/>" +
            $"<extLst><ext uri=\"{{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}}\" xmlns:x14=\"{X14}\"><x14:slicerStyles defaultSlicerStyle=\"SlicerStyleLight1\"/></ext></extLst></styleSheet>"),
            Type + "spreadsheetml.styles+xml");
        parts.Add("xl/sharedStrings.xml", Xml(
            $"<sst xmlns=\"{SNs}\" count=\"{references}\" uniqueCount=\"{sharedTexts.Length}\">" +
            string.Concat(sharedTexts.Select(t => t == "Merged" ? "<si><r><rPr><b/><sz val=\"11\"/><color theme=\"1\"/><rFont val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></rPr><t>Merged</t></r></si>" : $"<si><t>{t}</t></si>")) + "</sst>"),
            Type + "spreadsheetml.sharedStrings+xml");
        if (formulas)
            parts.Add("xl/calcChain.xml", Xml($"<calcChain xmlns=\"{SNs}\"><c r=\"G2\" i=\"1\"/><c r=\"F2\"/><c r=\"F3\"/><c r=\"F4\"/><c r=\"F5\"/><c r=\"F6\"/><c r=\"C5\" i=\"2\"/></calcChain>"),
                Type + "spreadsheetml.calcChain+xml");
        parts.Add("docProps/core.xml", Xml(
            "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" +
            "<dc:creator>Folira synthetic</dc:creator><dcterms:created xsi:type=\"dcterms:W3CDTF\">2026-01-01T00:00:00Z</dcterms:created></cp:coreProperties>"),
            "application/vnd.openxmlformats-package.core-properties+xml");
        parts.Add("docProps/app.xml", Xml(
            "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop></Properties>"),
            Type + "extended-properties+xml");
        parts.Add("docProps/custom.xml", Xml(
            "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Project\"><vt:lpwstr>Synthetic</vt:lpwstr></property></Properties>"),
            Type + "custom-properties+xml");
        return parts;
    }

    // A minimal synthetic Windows DEVMODEW (220 bytes): landscape A4, no driver data. Excel
    // refuses to open a package whose printer-settings part is not a DEVMODE.
    static byte[] DeviceMode()
    {
        var bytes = new byte[220];
        Encoding.Unicode.GetBytes("Synthetic printer").CopyTo(bytes, 0);
        BitConverter.GetBytes((ushort)0x0401).CopyTo(bytes, 64);
        BitConverter.GetBytes((ushort)220).CopyTo(bytes, 68);
        BitConverter.GetBytes(0x1u | 0x2u | 0x10u | 0x100u).CopyTo(bytes, 72);
        BitConverter.GetBytes((short)2).CopyTo(bytes, 76);
        BitConverter.GetBytes((short)9).CopyTo(bytes, 78);
        BitConverter.GetBytes((short)100).CopyTo(bytes, 84);
        BitConverter.GetBytes((short)1).CopyTo(bytes, 86);
        return bytes;
    }

    static string Theme()
    {
        string Fill() => "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
        string accents = string.Concat(new[] { "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47" }.Select((c, i) => $"<a:accent{i + 1}><a:srgbClr val=\"{c}\"/></a:accent{i + 1}>"));
        return "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Synthetic\"><a:themeElements>" +
            "<a:clrScheme name=\"Synthetic\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>" +
            "<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>" + accents +
            "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink></a:clrScheme>" +
            "<a:fontScheme name=\"Synthetic\"><a:majorFont><a:latin typeface=\"Calibri Light\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme>" +
            "<a:fmtScheme name=\"Synthetic\"><a:fillStyleLst>" + Fill() + Fill() + Fill() + "</a:fillStyleLst>" +
            "<a:lnStyleLst>" + string.Concat(Enumerable.Repeat("<a:ln w=\"6350\">" + Fill() + "</a:ln>", 3)) + "</a:lnStyleLst>" +
            "<a:effectStyleLst>" + string.Concat(Enumerable.Repeat("<a:effectStyle><a:effectLst/></a:effectStyle>", 3)) + "</a:effectStyleLst>" +
            "<a:bgFillStyleLst>" + Fill() + Fill() + Fill() + "</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>";
    }

    // Fill-down workbook with shared-formula groups (vertical and horizontal) and caches.
    internal static Parts SharedFormulaWorkbook()
    {
        var parts = new Parts();
        parts.Defaults.Add(("rels", "application/vnd.openxmlformats-package.relationships+xml"));
        parts.Defaults.Add(("xml", "application/xml"));
        parts.Add("_rels/.rels", Rels(Rel("rId1", "officeDocument", "xl/workbook.xml")), null);
        parts.Add("xl/workbook.xml", Xml($"<workbook xmlns=\"{SNs}\" xmlns:r=\"{RNs}\"><sheets><sheet name=\"Fill\" sheetId=\"1\" r:id=\"rId1\"/></sheets><calcPr calcId=\"191029\"/></workbook>"),
            Type + "spreadsheetml.sheet.main+xml");
        parts.Add("xl/_rels/workbook.xml.rels", Rels(Rel("rId1", "worksheet", "worksheets/sheet1.xml")), null);
        var rows = new StringBuilder($"<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Base</t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t>Times ten</t></is></c><c r=\"C1\" t=\"inlineStr\"><is><t>Running</t></is></c></row>");
        for (int r = 2; r <= 6; r++)
        {
            string b = r == 2 ? FormulaCell("B2", "t=\"shared\" ref=\"B2:B6\" si=\"0\"", "A2*10", 10) : FormulaCell("B" + r, "t=\"shared\" si=\"0\"", "", 10 * (r - 1));
            string c = r == 2 ? FormulaCell("C2", null, "B2", 10) : r == 3 ? FormulaCell("C3", "t=\"shared\" ref=\"C3:C6\" si=\"1\"", "C2+B3", 30) : FormulaCell("C" + r, "t=\"shared\" si=\"1\"", "", 10 * (r - 1) * r / 2);
            rows.Append($"<row r=\"{r}\">{NumberCell("A" + r, r - 1)}{b}{c}</row>");
        }
        rows.Append($"<row r=\"8\"><c r=\"A8\" t=\"inlineStr\"><is><t>Across</t></is></c>{FormulaCell("B8", "t=\"shared\" ref=\"B8:D8\" si=\"2\"", "B2+B3", 30)}{FormulaCell("C8", "t=\"shared\" si=\"2\"", "", 40)}{FormulaCell("D8", "t=\"shared\" si=\"2\"", "", 0)}</row>");
        parts.Add("xl/worksheets/sheet1.xml", Xml($"<worksheet xmlns=\"{SNs}\" xmlns:r=\"{RNs}\"><sheetData>{rows.ToString().Replace("></f>", "/>")}</sheetData></worksheet>"),
            Type + "spreadsheetml.worksheet+xml");
        return parts;
    }
}
