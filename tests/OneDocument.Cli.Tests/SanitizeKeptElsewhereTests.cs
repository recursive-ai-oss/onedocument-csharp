using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Inspection;
using Builder = RecursiveAI.OneDocument.Cli.Tests.TortureFiles.Builder;

namespace RecursiveAI.OneDocument.Cli.Tests;

/// <summary>The other places something could stay behind a report that said otherwise.</summary>
public partial class SanitizeKeptTests
{
    private const string W = TortureFiles.W;
    private const string R = TortureFiles.R;
    private const string A = TortureFiles.A;
    private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private const string Word = Ct + "wordprocessingml.";
    private const string Excel = Ct + "spreadsheetml.";
    private const string Sheet1 = "/xl/worksheets/sheet1.xml";
    private const string Drawing = "<drawing xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdD\"/>";

    // ---- what stays is named ----

    [Fact]
    public void A_signature_stays_and_is_listed() => AssertKept(
        Package("docx", (b, _) =>
        {
            b.Part("/_xmlsignatures/origin.sigs", "application/vnd.openxmlformats-package.digital-signature-origin", "<o/>");
            b.Part("/_xmlsignatures/sig1.xml", "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml", "<Signature>" + Planted + "</Signature>");
            b.Rel(null, "rId50", TortureFiles.PkgRel + "digital-signature/origin", "_xmlsignatures/origin.sigs");
            b.Rel("/_xmlsignatures/origin.sigs", "rId1", TortureFiles.PkgRel + "digital-signature/signature", "sig1.xml");
        }),
        InspectionCategory.PersonalInformation, "/_xmlsignatures/sig1.xml", "_xmlsignatures/sig1.xml");

    [Theory]
    [InlineData("xmlMaps")]
    [InlineData("customProperty")]
    public void Data_stored_beside_the_custom_xml_stays_and_is_listed(string type) => AssertKept(
        Package("xlsx", (b, _) =>
        {
            b.Part("/xl/data1.xml", "application/xml", "<d>" + Planted + "</d>");
            b.Rel(Sheet1, "rId1", OdRel + type, "data1.xml".Insert(0, "../"));
        }),
        InspectionCategory.CustomXml, "/xl/data1.xml", "xl/data1.xml");

    [Fact]
    public void Cell_smart_tags_and_users_of_protected_ranges_stay_and_are_listed()
    {
        byte[] input = Workbook(
            "<sheetData/><protectedRanges><protectedRange sqref=\"A1\" name=\"r\" securityDescriptor=\"" + Planted + "\"/></protectedRanges>"
            + "<smartTags><cellSmartTags r=\"A1\"><cellSmartTag type=\"0\"><cellSmartTagPr key=\"k\" val=\"" + Planted + "\"/></cellSmartTag></cellSmartTags></smartTags>");
        AssertKept(input, InspectionCategory.PersonalInformation, "S!protectedRanges", "xl/worksheets/sheet1.xml");
        AssertKept(input, InspectionCategory.CustomXml, "S!smartTags", "xl/worksheets/sheet1.xml");
    }

    [Fact]
    public void The_workbook_a_chart_is_linked_to_and_the_source_of_a_pivot_cache_are_listed_as_links()
    {
        byte[] input = Workbook("<sheetData/>" + Drawing, (b, _) =>
        {
            Chart(b, "<c:externalData xmlns:r=\"" + R + "\" r:id=\"rId1\"/>");
            b.Rel("/xl/charts/chart1.xml", "rId1", OdRel + "package", "file:///C:/" + Planted + ".xlsx", external: true);
            b.Part("/xl/pivotCache/pivotCacheDefinition1.xml", Excel + "pivotCacheDefinition+xml", "<pivotCacheDefinition xmlns=\"" + S + "\" xmlns:r=\"" + R + "\"><cacheSource type=\"worksheet\"><worksheetSource ref=\"A1:B2\" sheet=\"X\" r:id=\"rId1\"/></cacheSource></pivotCacheDefinition>");
            b.Rel("/xl/workbook.xml", "rId9", OdRel + "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml");
            b.Rel("/xl/pivotCache/pivotCacheDefinition1.xml", "rId1", OdRel + "externalLinkPath", "file:///C:/" + Planted + ".xlsx", external: true);
        });
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Everything);
        InspectionReport again = Inspect(output);
        Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(InspectionCategory.ExternalLinks));
        foreach (string where in (string[])["/xl/charts/chart1.xml!rId1", "/xl/pivotCache/pivotCacheDefinition1.xml!rId1"])
        {
            Assert.Contains(report.NotRemoved, n => n.Category == InspectionCategory.ExternalLinks && n.Location == where);
            Assert.Contains(again.FindingsOf(InspectionCategory.ExternalLinks), f => f.Location == where);
        }

        Assert.Contains(Planted, Parts(output), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<v:rect id=\"r1\" style=\"visibility:hidden\"><v:textbox>PLANTED-Stays</v:textbox></v:rect><v:rect id=\"r2\"/>")]
    [InlineData("<v:group><v:shape id=\"r1\" style=\"visibility:hidden\"><v:textbox>PLANTED-Stays</v:textbox></v:shape></v:group>")]
    public void A_hidden_legacy_shape_with_others_around_it_stays_and_is_listed(string shapes) =>
        AssertKept(Document("<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\">" + shapes + "</w:pict></w:r></w:p>"), InspectionCategory.InvisibleContent, "/word/document.xml!r1", "word/document.xml");

    [Fact]
    public void A_hidden_legacy_shape_of_a_sheet_that_is_no_note_stays_and_is_listed()
    {
        byte[] input = Workbook("<sheetData/><legacyDrawing xmlns:r=\"" + R + "\" r:id=\"rId1\"/>", (b, _) => Vml(b, "<v:rect id=\"r1\" style=\"visibility:hidden\"><v:textbox>" + Planted + "</v:textbox></v:rect>"));
        AssertKept(input, InspectionCategory.InvisibleContent, "/xl/drawings/vmlDrawing1.vml!r1", "xl/drawings/vmlDrawing1.vml");
    }

    [Fact]
    public void Ink_inside_a_legacy_shape_stays_and_is_listed() => AssertKept(
        Document("<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"><v:shape id=\"i\"><o:ink i=\"" + Planted + "\"/></v:shape></w:pict></w:r></w:p>"),
        InspectionCategory.Ink, "/word/document.xml", "word/document.xml");

    [Fact]
    public void A_co_authoring_conflict_mark_stays_and_is_listed() => AssertKept(
        Document("<w:p><w14:conflictIns xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w:id=\"1\" w:author=\"a\"><w:r><w:t>" + Planted + "</w:t></w:r></w14:conflictIns></w:p>"),
        InspectionCategory.Revisions, "/word/document.xml", "word/document.xml");

    [Theory]
    [InlineData("<sheetFormatPr defaultColWidth=\"0\"/>", "S!default column width")]
    [InlineData("<sheetFormatPr defaultRowHeight=\"0\" customHeight=\"1\"/>", "S!default row height")]
    public void A_sheet_that_hides_by_default_is_listed(string format, string where) =>
        AssertKept(Workbook(format + "<sheetData>" + Row(1, "", Cell("A1", Planted)) + "</sheetData>"), InspectionCategory.HiddenRowsColumns, where, "xl/worksheets/sheet1.xml");

    [Theory]
    [InlineData("application/vnd.ms-excel.macrosheet+xml", "xlMacrosheet")]
    [InlineData(Excel + "dialogsheet+xml", "dialogsheet")]
    public void Hidden_rows_of_a_macro_or_dialog_sheet_are_listed(string type, string relation)
    {
        byte[] input = Package("xlsx", (b, main) =>
        {
            b.Part("/xl/other/sheet9.xml", type, "<worksheet xmlns=\"" + S + "\"><sheetData>" + Row(1, " hidden=\"1\"", Cell("A1", Planted)) + "</sheetData></worksheet>");
            b.Rel(main, "rId2", OdRel + relation, "other/sheet9.xml");
        }, sheets: "<sheet name=\"M\" sheetId=\"2\" r:id=\"rId2\"/>");
        AssertKept(input, InspectionCategory.HiddenRowsColumns, "M!rows", "xl/other/sheet9.xml", options: SanitizeOptions.Default);
    }

    [Theory]
    [InlineData("chart")]
    [InlineData("pivot")]
    [InlineData("pivot-by-name")]
    public void Hidden_rows_a_chart_or_pivot_cache_keeps_a_copy_of_stay_hidden(string copy)
    {
        byte[] input = Workbook(
            "<sheetData>" + Row(1, "", Cell("A1", "h")) + Row(2, " hidden=\"1\"", Cell("A2", Planted)) + "</sheetData>" + (copy == "chart" ? Drawing : string.Empty),
            (b, main) =>
            {
                if (copy == "chart")
                {
                    Chart(b, "<c:ser><c:tx><c:strRef><c:f>S!$A$2</c:f><c:strCache><c:pt idx=\"0\"><c:v>" + Planted + "</c:v></c:pt></c:strCache></c:strRef></c:tx></c:ser>");
                    return;
                }

                string source = copy == "pivot" ? "ref=\"A1:A2\" sheet=\"S\"" : "name=\"Source\"";
                b.Part("/xl/pivotCache/pivotCacheDefinition1.xml", Excel + "pivotCacheDefinition+xml", "<pivotCacheDefinition xmlns=\"" + S + "\"><cacheSource type=\"worksheet\"><worksheetSource " + source + "/></cacheSource></pivotCacheDefinition>");
                b.Rel(main, "rId9", OdRel + "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml");
            },
            names: "<definedNames><definedName name=\"Source\">S!$A$1:$A$2</definedName></definedNames>");
        AssertKept(input, InspectionCategory.HiddenRowsColumns, "S!rows 2", "xl/worksheets/sheet1.xml", found: "S!rows");
    }

    [Theory]
    [InlineData("chartex")]
    [InlineData("pivot-by-table")]
    public void A_hidden_sheet_that_another_part_copies_from_stays(string by)
    {
        byte[] input = Package("xlsx", (b, main) =>
        {
            b.Part("/xl/worksheets/sheet2.xml", Excel + "worksheet+xml", "<worksheet xmlns=\"" + S + "\"><sheetData>" + Row(1, "", Cell("A1", Planted)) + "</sheetData></worksheet>");
            b.Rel(main, "rId2", OdRel + "worksheet", "worksheets/sheet2.xml");
            if (by == "chartex")
            {
                b.Part("/xl/charts/chartEx1.xml", "application/vnd.ms-office.chartex+xml", "<cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"><cx:f>H!$A$1</cx:f></cx:chartSpace>");
                b.Rel(Sheet1, "rId1", "http://schemas.microsoft.com/office/2014/relationships/chartEx", "../charts/chartEx1.xml");
                return;
            }

            b.Part("/xl/tables/table1.xml", Excel + "table+xml", "<table xmlns=\"" + S + "\" id=\"1\" name=\"Data\" displayName=\"Data\" ref=\"A1:A2\"/>");
            b.Rel("/xl/worksheets/sheet2.xml", "rId1", OdRel + "table", "../tables/table1.xml");
            b.Part("/xl/pivotCache/pivotCacheDefinition1.xml", Excel + "pivotCacheDefinition+xml", "<pivotCacheDefinition xmlns=\"" + S + "\"><cacheSource type=\"worksheet\"><worksheetSource name=\"Data\"/></cacheSource></pivotCacheDefinition>");
            b.Rel(main, "rId9", OdRel + "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml");
        }, sheets: "<sheet name=\"H\" sheetId=\"2\" state=\"hidden\" r:id=\"rId2\"/>");
        AssertKept(input, InspectionCategory.HiddenSheets, "workbook!H", "xl/worksheets/sheet2.xml");
    }

    [Fact]
    public void Strings_that_cannot_be_told_apart_are_listed_when_cells_are_cleared()
    {
        byte[] input = Workbook(
            "<sheetData>" + Row(1, "", "<c r=\"A1\" t=\"s\"><v>x</v></c>") + Row(2, " hidden=\"1\"", "<c r=\"A2\" t=\"s\"><v>0</v></c>") + "</sheetData>",
            (b, main) =>
            {
                b.Part("/xl/sharedStrings.xml", Excel + "sharedStrings+xml", "<sst xmlns=\"" + S + "\"><si><t>" + Planted + "</t></si></sst>");
                b.Rel(main, "rId9", OdRel + "sharedStrings", "sharedStrings.xml");
            });
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Default);
        Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(InspectionCategory.HiddenRowsColumns));
        Assert.Contains(report.NotRemoved, n => n.Category == InspectionCategory.HiddenRowsColumns && n.Location == Sheet1);
        Assert.Contains(Inspect(output).Notes, n => n.Contains("shared-string", StringComparison.Ordinal));
        Assert.Contains(Planted, Text(output, "xl/sharedStrings.xml"), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Aside\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"20000000\" y=\"0\"/><a:ext cx=\"100\" cy=\"100\"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>PLANTED-Stays</a:t></a:r></a:p></p:txBody></p:sp>")]
    public void A_shape_off_the_slide_inside_a_group_that_reaches_onto_it_is_listed(string outside)
    {
        string group = "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"2\" name=\"G\"/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"20000100\" cy=\"100\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"20000100\" cy=\"100\"/></a:xfrm></p:grpSpPr>" + outside + "</p:grpSp>";
        AssertKept(Slide(group), InspectionCategory.OffSlideContent, "slide 1 (/ppt/slides/slide1.xml)!Aside", "ppt/slides/slide1.xml");
    }

    [Fact]
    public void The_picture_of_a_layout_placeholder_off_the_slide_is_listed()
    {
        byte[] input = Slide(string.Empty, (b, slide) =>
        {
            b.Part("/ppt/slideLayouts/slideLayout1.xml", Ct + "presentationml.slideLayout+xml", SlideXml("sldLayout", "<p:pic><p:nvPicPr><p:cNvPr id=\"3\" name=\"Logo\" descr=\"" + Planted + "\"/><p:nvPr><p:ph type=\"pic\"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip/></p:blipFill><p:spPr><a:xfrm><a:off x=\"20000000\" y=\"0\"/><a:ext cx=\"100\" cy=\"100\"/></a:xfrm></p:spPr></p:pic>"));
            b.Rel(slide, "rId1", OdRel + "slideLayout", "../slideLayouts/slideLayout1.xml");
        });
        AssertKept(input, InspectionCategory.OffSlideContent, "slide layout (/ppt/slideLayouts/slideLayout1.xml)!Logo", "ppt/slideLayouts/slideLayout1.xml");
    }

    // ---- what is removed ----

    [Fact]
    public void The_session_id_of_a_style_is_removed() => AssertRemoved(
        Package("docx", (b, main) =>
        {
            b.Part("/word/styles.xml", Word + "styles+xml", "<w:styles xmlns:w=\"" + W + "\"><w:style w:styleId=\"A\"><w:rsid w:val=\"00ABCDEF\"/></w:style></w:styles>");
            b.Rel(main, "rId1", OdRel + "styles", "styles.xml");
        }),
        InspectionCategory.PersonalInformation, "00ABCDEF");

    [Fact]
    public void The_user_who_refreshed_a_pivot_table_is_removed() => AssertRemoved(
        Package("xlsx", (b, main) =>
        {
            b.Part("/xl/pivotCache/pivotCacheDefinition1.xml", Excel + "pivotCacheDefinition+xml", "<pivotCacheDefinition xmlns=\"" + S + "\" refreshedBy=\"" + Planted + "\"/>");
            b.Rel(main, "rId9", OdRel + "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml");
        }),
        InspectionCategory.PersonalInformation, Planted);

    [Fact]
    public void Collapsed_headings_of_a_header_are_expanded() => AssertRemoved(
        Header("<w:p><w:pPr><w15:collapsed xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\"/></w:pPr></w:p>"),
        InspectionCategory.CollapsedHeadings, "collapsed", SanitizeOptions.Only(InspectionCategory.CollapsedHeadings));

    [Theory]
    [InlineData("<w:p><w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FC\"/></w:r></w:p>", "F0FC")]
    [InlineData("<w:altChunk xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdMissing\"/>", "altChunk")]
    public void A_header_of_a_symbol_or_imported_content_is_removed(string content, string planted) =>
        AssertRemoved(Header(content), InspectionCategory.HeadersFooters, planted);

    [Fact]
    public void A_hidden_legacy_shape_on_its_own_is_removed() => AssertRemoved(
        Document("<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:rect style=\"visibility:hidden\"><v:textbox>PLANTED-Stays</v:textbox></v:rect></w:pict></w:r></w:p>"),
        InspectionCategory.InvisibleContent, Planted);

    [Fact]
    public void A_hidden_shape_drawn_on_a_chart_is_removed() => AssertRemoved(
        Workbook("<sheetData/>" + Drawing, (b, _) =>
        {
            b.Part("/xl/drawings/chartShapes1.xml", Ct + "drawingml.chartshapes+xml", "<c:userShapes xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:cdr=\"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing\" xmlns:a=\"" + A + "\"><cdr:relSizeAnchor><cdr:sp><cdr:nvSpPr><cdr:cNvPr id=\"2\" name=\"n\" hidden=\"1\"/></cdr:nvSpPr><cdr:txBody><a:p><a:r><a:t>" + Planted + "</a:t></a:r></a:p></cdr:txBody></cdr:sp></cdr:relSizeAnchor></c:userShapes>");
            Chart(b, string.Empty);
            b.Rel("/xl/charts/chart1.xml", "rId1", OdRel + "chartUserShapes", "../drawings/chartShapes1.xml");
        }),
        InspectionCategory.InvisibleContent, Planted);

    [Fact]
    public void An_add_in_frame_goes_with_the_picture_of_what_it_showed()
    {
        const string we = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11";
        byte[] input = Slide(
            "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"we\" xmlns:we=\"" + we + "\"><p:graphicFrame><a:graphic><a:graphicData><we:webextensionref xmlns:r=\"" + R + "\" r:id=\"rId5\"/></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>"
            + "<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id=\"4\" name=\"a\" descr=\"" + Planted + "\"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent>",
            (b, slide) =>
            {
                b.Part("/ppt/webextensions/webextension1.xml", "application/vnd.ms-office.webextension+xml", "<we:webextension xmlns:we=\"" + we + "\"/>");
                b.Rel(slide, "rId5", "http://schemas.microsoft.com/office/2011/relationships/webextension", "../webextensions/webextension1.xml");
            });
        AssertRemoved(input, InspectionCategory.WebExtensions, Planted);
    }

    [Fact]
    public void Note_boxes_with_text_and_no_comments_part_are_removed() => AssertRemoved(
        Workbook("<sheetData/><legacyDrawing xmlns:r=\"" + R + "\" r:id=\"rId1\"/>", (b, _) =>
            Vml(b, "<v:shape id=\"n\" style=\"visibility:hidden\"><v:textbox>" + Planted + "</v:textbox><x:ClientData ObjectType=\"Note\"/></v:shape>")),
        InspectionCategory.Comments, Planted);

    [Fact]
    public void Publishing_paths_of_a_sheet_are_removed() => AssertRemoved(
        Workbook("<sheetData/><webPublishItems><webPublishItem id=\"1\" destinationFile=\"C:\\" + Planted + "\"/></webPublishItems>"),
        InspectionCategory.Properties, Planted);

    [Fact]
    public void Headers_of_a_dialog_sheet_and_of_a_chart_are_removed()
    {
        byte[] dialog = Package("xlsx", (b, main) =>
        {
            b.Part("/xl/other/sheet9.xml", Excel + "dialogsheet+xml", "<dialogsheet xmlns=\"" + S + "\"><headerFooter><oddHeader>" + Planted + "</oddHeader></headerFooter></dialogsheet>");
            b.Rel(main, "rId2", OdRel + "dialogsheet", "other/sheet9.xml");
        }, sheets: "<sheet name=\"D\" sheetId=\"2\" r:id=\"rId2\"/>");
        AssertRemoved(dialog, InspectionCategory.HeadersFooters, Planted);
        byte[] chart = Workbook("<sheetData/>" + Drawing, (b, _) => Chart(b, "<c:printSettings><c:headerFooter><c:oddHeader>" + Planted + "</c:oddHeader></c:headerFooter></c:printSettings>"));
        AssertRemoved(chart, InspectionCategory.HeadersFooters, Planted);
    }

    [Fact]
    public void Cells_without_positions_in_a_hidden_column_are_cleared_and_the_others_stay_where_they_are()
    {
        byte[] input = Workbook("<cols><col min=\"2\" max=\"2\" hidden=\"1\"/></cols><sheetData><row><c t=\"inlineStr\"><is><t>a</t></is></c><c t=\"inlineStr\"><is><t>" + Planted + "</t></is></c><c><v>3</v></c></row></sheetData>");
        AssertRemoved(input, InspectionCategory.HiddenRowsColumns, Planted);
        Assert.Contains("r=\"C1\"", Text(Clean(input, SanitizeOptions.Default).Output, "xl/worksheets/sheet1.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void A_validation_list_in_the_extension_list_of_cleared_cells_goes_with_them() => AssertRemoved(
        Workbook("<sheetData>" + Row(1, " hidden=\"1\"", Cell("A1", "x")) + "</sheetData><extLst><ext uri=\"{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:dataValidations count=\"1\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:dataValidation type=\"list\"><x14:formula1><xm:f>\"" + Planted + "\"</xm:f></x14:formula1><xm:sqref>A1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"),
        InspectionCategory.HiddenRowsColumns, Planted);

    // As Excel writes a form control: the drawing shape is always marked hidden, and the legacy shape says whether the control shows.
    [Theory]
    [InlineData("")]
    [InlineData(";visibility:hidden")]
    public void A_form_control_is_not_removed_as_a_hidden_shape(string visibility)
    {
        byte[] input = Workbook(
            "<sheetData/><drawing xmlns:r=\"" + R + "\" r:id=\"rIdD\"/><legacyDrawing xmlns:r=\"" + R + "\" r:id=\"rId1\"/>"
            + "<controls><control xmlns:r=\"" + R + "\" shapeId=\"1027\" r:id=\"rId3\" name=\"check\"/></controls>",
            (b, _) =>
            {
                Vml(b, "<v:shape id=\"check\" o:spid=\"_x0000_s1027\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" style=\"position:absolute" + visibility + "\"><x:ClientData ObjectType=\"Checkbox\"/></v:shape>");
                b.Part("/xl/drawings/drawing1.xml", Ct + "drawing+xml", "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><mc:Choice Requires=\"a14\">"
                    + "<xdr:twoCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"" + A + "\"><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"1027\" name=\"check\" hidden=\"1\"><a:extLst><a:ext uri=\"{63B3BB69-23CF-44E3-9099-C40C66FF867C}\"><a14:compatExt spid=\"_x0000_s1027\"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvSpPr>"
                    + "<xdr:txBody><a:p><a:r><a:t>" + Planted + "</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></mc:Choice></mc:AlternateContent>");
                b.Part("/xl/ctrlProps/ctrlProp1.xml", "application/vnd.ms-excel.controlproperties+xml", "<formControlPr objectType=\"CheckBox\"/>");
                b.Rel(Sheet1, "rIdD", OdRel + "drawing", "../drawings/drawing1.xml");
                b.Rel(Sheet1, "rId3", OdRel + "ctrlProp", "../ctrlProps/ctrlProp1.xml");
            });
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Everything);
        Assert.Contains(Planted, Text(output, "xl/drawings/drawing1.xml"), StringComparison.Ordinal);
        Assert.Equal(0, report.RemovedCount(InspectionCategory.InvisibleContent));
        if (visibility.Length == 0)
        {
            Assert.Equal(SanitizeStatus.NothingFound, report.StatusOf(InspectionCategory.InvisibleContent));
            return;
        }

        Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(InspectionCategory.InvisibleContent));
        Assert.Contains(report.NotRemoved, n => n.Location == "/xl/drawings/vmlDrawing1.vml!check");
        Assert.Contains(Inspect(output).FindingsOf(InspectionCategory.InvisibleContent), f => f.Location == "/xl/drawings/vmlDrawing1.vml!check");
    }

    // ---- reported only ----

    [Fact]
    public void An_embedded_package_wherever_it_is_kept_and_an_import_into_a_header_are_found()
    {
        byte[] input = Package("docx", body: "<w:p w:x=\"rId50\" w:y=\"rId51\"/>", add: (b, main) =>
        {
            b.Binary("/word/other.dat", "application/octet-stream", Encoding.ASCII.GetBytes(Planted));
            b.Rel(main, "rId50", OdRel + "package", "other.dat");
            b.Part("/word/header1.xml", Word + "header+xml", "<w:hdr xmlns:w=\"" + W + "\" xmlns:r=\"" + R + "\"><w:altChunk r:id=\"rId1\"/></w:hdr>");
            b.Binary("/word/chunk.html", "text/html", Encoding.ASCII.GetBytes(Planted));
            b.Rel(main, "rId51", OdRel + "header", "header1.xml");
            b.Rel("/word/header1.xml", "rId1", OdRel + "aFChunk", "chunk.html");
        });
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Only(InspectionCategory.EmbeddedObjects));
        Assert.Equal(SanitizeStatus.ReportOnly, report.StatusOf(InspectionCategory.EmbeddedObjects));
        InspectionReport again = Inspect(output);
        foreach (string where in (string[])["/word/other.dat", "/word/header1.xml!rId1"])
        {
            Assert.Contains(report.NotRemoved, n => n.Location == where);
            Assert.Contains(again.FindingsOf(InspectionCategory.EmbeddedObjects), f => f.Location == where);
        }
    }

    // ---- helpers ----

    private static void AssertKept(byte[] input, InspectionCategory category, string where, string holder, string? found = null, SanitizeOptions? options = null)
    {
        (byte[] output, SanitizeReport report) = Clean(input, options ?? SanitizeOptions.Everything);
        Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(category));
        Assert.Contains(report.NotRemoved, n => n.Category == category && n.Location == where);
        Assert.Contains(Inspect(output).FindingsOf(category), f => f.Location == (found ?? where));
        Assert.Contains("PLANTED", Text(output, holder), StringComparison.Ordinal);
    }

    private static void AssertRemoved(byte[] input, InspectionCategory category, string planted, SanitizeOptions? options = null)
    {
        Assert.True(Inspect(input).CountOf(category) > 0);
        (byte[] output, SanitizeReport report) = Clean(input, options ?? SanitizeOptions.Default);
        Assert.Equal(SanitizeStatus.Removed, report.StatusOf(category));
        Assert.Equal(0, Inspect(output).CountOf(category));
        Assert.DoesNotContain(planted, Parts(output), StringComparison.Ordinal);
    }

    private static string Cell(string at, string text) => "<c r=\"" + at + "\" t=\"inlineStr\"><is><t>" + text + "</t></is></c>";

    private static string Row(int number, string attributes, string cells) => "<row r=\"" + number + "\"" + attributes + ">" + cells + "</row>";

    private static byte[] Document(string body) => Package("docx", (b, _) => { }, body: body);

    private static byte[] Header(string content) => Package("docx", (b, main) =>
    {
        b.Part("/word/header1.xml", Word + "header+xml", "<w:hdr xmlns:w=\"" + W + "\">" + content + "</w:hdr>");
        b.Rel(main, "rId51", OdRel + "header", "header1.xml");
    });

    private static byte[] Workbook(string sheet, Action<Builder, string>? add = null, string names = "") =>
        Package("xlsx", add ?? ((_, _) => { }), sheetContent: sheet, names: names);

    private static void Vml(Builder b, string shapes)
    {
        b.Part("/xl/drawings/vmlDrawing1.vml", Ct + "vmlDrawing", "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">" + shapes + "</xml>");
        b.Rel(Sheet1, "rId1", OdRel + "vmlDrawing", "../drawings/vmlDrawing1.vml");
    }

    private static void Chart(Builder b, string content)
    {
        b.Part("/xl/charts/chart1.xml", Ct + "drawingml.chart+xml", "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" + content + "</c:chartSpace>");
        b.Part("/xl/drawings/drawing1.xml", Ct + "drawing+xml", "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:r=\"" + R + "\" r:id=\"rId1\"/>");
        b.Rel(Sheet1, "rIdD", OdRel + "drawing", "../drawings/drawing1.xml");
        b.Rel("/xl/drawings/drawing1.xml", "rId1", OdRel + "chart", "../charts/chart1.xml");
    }

    private static string SlideXml(string root, string shapes) =>
        "<p:" + root + " xmlns:p=\"" + P + "\" xmlns:a=\"" + A + "\"><p:cSld><p:spTree>" + shapes + "</p:spTree></p:cSld></p:" + root + ">";

    private static byte[] Slide(string shapes, Action<Builder, string>? add = null) => Package("pptx", (b, main) =>
    {
        const string slide = "/ppt/slides/slide1.xml";
        b.Part(slide, Ct + "presentationml.slide+xml", SlideXml("sld", shapes));
        b.Rel(main, "rId2", OdRel + "slide", "slides/slide1.xml");
        add?.Invoke(b, slide);
    }, body: "<p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst><p:sldSz cx=\"9144000\" cy=\"6858000\"/>");
}
