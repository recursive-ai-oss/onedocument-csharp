using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Inspection;

namespace RecursiveAI.OneDocument.Cli.Tests;

/// <summary>What only removed content referred to goes with it, and what is found by type or still referred to stays.</summary>
public partial class SanitizeLeftoverTests
{
    private const string Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private const string Word = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Drawing = "application/vnd.openxmlformats-officedocument.drawingml.";
    private const string Sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string Pres = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string Changed = "w:id=\"700\" w:author=\"a\" w:date=\"2020-01-01T00:00:00Z\"";

    // ---- packages stored in pieces ----

    [Fact]
    public void A_package_stored_in_pieces_is_refused_and_nothing_is_written()
    {
        byte[] input = Zip(
        [
            ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/><Override PartName=\"/word/document.xml\" ContentType=\"" + Word + "document.main+xml\"/></Types>"),
            ("_rels/.rels", Relationships(Relationship("rId1", "officeDocument", "word/document.xml"))),
            ("word/document.xml", "<w:document xmlns:w=\"" + W + "\" xmlns:r=\"" + R + "\"><w:body><w:p><w:r><w:pict r:id=\"rIdI\"/></w:r></w:p></w:body></w:document>"),
            ("word/_rels/document.xml.rels", Relationships(Relationship("rIdI", "image", "media/p.png"))),
            ("word/media/p.png/[0].piece", "first"),
            ("word/media/p.png/[1].last.piece", "second"),
        ], string.Empty);

        using var output = new MemoryStream();
        Assert.Throws<OfficeUnsupportedException>(() => Sanitizer.Sanitize(new MemoryStream(input), output));
        Assert.Equal(0, output.Length);

        using var document = Documents.Document.Open(new MemoryStream(input));
        Assert.Throws<OfficeUnsupportedException>(() => document.Sanitize());
        using var saved = new MemoryStream();
        document.SaveAs(saved, OfficeFormat.Docx);
        using var archive = new ZipArchive(new MemoryStream(saved.ToArray()), ZipArchiveMode.Read);
        Assert.NotNull(archive.GetEntry("word/media/p.png/[1].last.piece"));
    }

    // ---- references that go with the removed content ----

    [Theory]
    [InlineData("hidden-run")]
    [InlineData("hidden-shape")]
    [InlineData("tracked-deletion")]
    [InlineData("nothing")]
    public void A_chart_goes_with_the_only_content_that_showed_it(string how)
    {
        string drawing = "<w:drawing><wp:inline xmlns:wp=\"" + Wp + "\" xmlns:a=\"" + A + "\"><wp:docPr id=\"5\" name=\"c\"" + (how == "hidden-shape" ? " hidden=\"1\"" : string.Empty)
            + "/><a:graphic><a:graphicData uri=\"" + C + "\"><c:chart xmlns:c=\"" + C + "\" r:id=\"rIdC\"/></a:graphicData></a:graphic></wp:inline></w:drawing>";
        string run = how switch
        {
            "nothing" => string.Empty,
            "hidden-run" => "<w:r><w:rPr><w:vanish/></w:rPr>" + drawing + "</w:r>",
            "tracked-deletion" => "<w:del " + Changed + "><w:r>" + drawing + "</w:r></w:del>",
            _ => "<w:r>" + drawing + "</w:r>",
        };
        byte[] input = WordFile(
            "<w:p>" + Run("Marmalade") + run + "</w:p>",
            ("word/charts/chart1.xml", "<c:chartSpace xmlns:c=\"" + C + "\"><c:v>" + Secret + "</c:v></c:chartSpace>", "chart", Drawing + "chart+xml"));
        (byte[] output, _) = Clean(input);
        AssertGone(output);
        Assert.Contains("Marmalade", Text(output, "word/document.xml"), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("footnote", "hidden")]
    [InlineData("footnote", "deleted")]
    [InlineData("endnote", "hidden")]
    [InlineData("comment", "hidden")]
    public void A_note_goes_with_its_only_reference(string kind, string how)
    {
        string mark = "<w:" + kind + "Reference w:id=\"1\"/>";
        string run = how == "hidden" ? "<w:r><w:rPr><w:vanish/></w:rPr>" + mark + "</w:r>" : "<w:del " + Changed + "><w:r>" + mark + "</w:r></w:del>";
        string separator = kind == "comment" ? string.Empty : "<w:" + kind + " w:type=\"separator\" w:id=\"0\"><w:p/></w:" + kind + ">";
        string part = "<w:" + kind + "s xmlns:w=\"" + W + "\">" + separator + "<w:" + kind + " w:id=\"1\"><w:p>" + Run(Secret) + "</w:p></w:" + kind + "></w:" + kind + "s>";
        byte[] input = WordFile("<w:p>" + Run("Marmalade") + run + "</w:p>", ("word/notes.xml", part, kind + "s", Word + kind + "s+xml"));
        var options = SanitizeOptions.Only(InspectionCategory.HiddenText, InspectionCategory.Revisions);
        using var output = new MemoryStream();
        Sanitizer.Sanitize(new MemoryStream(input), output, options);
        AssertGone(output.ToArray());
        if (separator.Length > 0)
        {
            Assert.Contains("separator", Text(output.ToArray(), "word/notes.xml"), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Parts_found_by_their_type_stay()
    {
        (string, string, string, string) Part(string name, string relation) => ("word/" + name + ".xml", "<x>Marmalade</x>", relation, "application/xml");
        byte[] input = WordFile(
            "<w:p><w:r><w:t>text</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>",
            Part("theme", "theme"), Part("settings", "settings"), Part("numbering", "numbering"), Part("fontTable", "fontTable"), Part("web", "webSettings"),
            ("word/footnotes.xml", "<w:footnotes xmlns:w=\"" + W + "\"><w:footnote w:id=\"1\"><w:p>" + Run("Marmalade") + "</w:p></w:footnote></w:footnotes>", "footnotes", Word + "footnotes+xml"));
        (byte[] output, _) = Clean(input);
        using var archive = new ZipArchive(new MemoryStream(output), ZipArchiveMode.Read);
        foreach (string name in (string[])["styles", "theme", "settings", "numbering", "fontTable", "web", "footnotes"])
        {
            Assert.NotNull(archive.GetEntry("word/" + name + ".xml"));
        }

        Assert.Contains("Marmalade", Text(output, "word/footnotes.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void A_sheet_the_workbook_does_not_list_goes_with_its_strings()
    {
        byte[] input = Package(
        [
            ("_rels/.rels", Relationships(Relationship("rId1", "officeDocument", "xl/workbook.xml")), null),
            ("xl/workbook.xml", "<workbook xmlns=\"" + S + "\" xmlns:r=\"" + R + "\"><sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>", Sheet + "sheet.main+xml"),
            ("xl/_rels/workbook.xml.rels", Relationships(Relationship("rId1", "worksheet", "worksheets/sheet1.xml") + Relationship("rId2", "sharedStrings", "sharedStrings.xml") + Relationship("rId3", "worksheet", "worksheets/sheet2.xml")), null),
            ("xl/worksheets/sheet1.xml", "<worksheet xmlns=\"" + S + "\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row></sheetData></worksheet>", Sheet + "worksheet+xml"),
            ("xl/worksheets/sheet2.xml", "<worksheet xmlns=\"" + S + "\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>1</v></c></row></sheetData></worksheet>", Sheet + "worksheet+xml"),
            ("xl/sharedStrings.xml", "<sst xmlns=\"" + S + "\"><si><t>Marmalade</t></si><si><t>" + Secret + "</t></si></sst>", Sheet + "sharedStrings+xml"),
        ]);
        (byte[] output, _) = Clean(input);
        AssertGone(output);
        Assert.Contains("Marmalade", Text(output, "xl/sharedStrings.xml"), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("slide")]
    [InlineData("chart")]
    public void A_slide_or_chart_that_nothing_shows_goes(string what)
    {
        string content = "<x>" + Secret + "</x>";
        byte[] input = what == "slide"
            ? Deck(Shape(string.Empty, Near, "Marmalade"), string.Empty, ("rId9", "slide", "slides/slide9.xml"), [("ppt/slides/slide9.xml", content, Pres + "slide+xml")])
            : Deck(Shape(string.Empty, Near, "Marmalade"), Relationship("rId9", "chart", "../charts/chart1.xml"), null, [("ppt/charts/chart1.xml", content, Drawing + "chart+xml")]);
        (byte[] output, _) = Clean(input);
        AssertGone(output);
    }

    [Theory]
    [InlineData("hidden=\"1\"", 0)]
    [InlineData("", 99000000)]
    public void The_stored_drawing_of_a_removed_diagram_goes(string hidden, int x)
    {
        string frame(string id, string rel, string extra, int at) => "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"" + id + "\" name=\"d" + id + "\" " + extra + "/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\""
            + at + "\" y=\"0\"/><a:ext cx=\"1000\" cy=\"1000\"/></p:xfrm><a:graphic><a:graphicData uri=\"" + Dgm + "\"><dgm:relIds xmlns:dgm=\"" + Dgm + "\" r:dm=\"" + rel + "\"/></a:graphicData></a:graphic></p:graphicFrame>";
        static string Data(string drawing) => "<dgm:dataModel xmlns:dgm=\"" + Dgm + "\" xmlns:a=\"" + A + "\"><dgm:extLst><a:ext uri=\"x\"><dsp:dataModelExt xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" relId=\"" + drawing + "\"/></a:ext></dgm:extLst></dgm:dataModel>";
        byte[] input = Deck(
            frame("40", "rId11", hidden, x) + frame("41", "rId21", string.Empty, 100),
            Relationship("rId11", "diagramData", "../diagrams/data1.xml") + Relationship("rId12", "diagramDrawing", "../diagrams/drawing1.xml")
            + Relationship("rId21", "diagramData", "../diagrams/data2.xml") + Relationship("rId22", "diagramDrawing", "../diagrams/drawing2.xml"),
            null,
            [
                ("ppt/diagrams/data1.xml", Data("rId12"), Drawing + "diagramData+xml"),
                ("ppt/diagrams/drawing1.xml", "<x>" + Secret + "</x>", "application/vnd.ms-office.drawingml.diagramDrawing+xml"),
                ("ppt/diagrams/data2.xml", Data("rId22"), Drawing + "diagramData+xml"),
                ("ppt/diagrams/drawing2.xml", "<x>Marmalade</x>", "application/vnd.ms-office.drawingml.diagramDrawing+xml"),
            ]);
        (byte[] output, _) = Clean(input);
        AssertGone(output);
        Assert.Contains("Marmalade", Text(output, "ppt/diagrams/drawing2.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void A_hidden_shape_inside_a_Word_group_is_removed()
    {
        string Box(string id, string extra, string text) => "<wps:wsp><wps:cNvPr id=\"" + id + "\" name=\"s" + id + "\"" + extra + "/><wps:cNvSpPr/><wps:spPr/><wps:txbx><w:txbxContent><w:p>" + Run(text) + "</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>";
        string group = "<w:r><w:drawing><wp:inline xmlns:wp=\"" + Wp + "\" xmlns:a=\"" + A + "\" xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wp:docPr id=\"1\" name=\"g\"/><a:graphic><a:graphicData uri=\"g\"><wpg:wgp>"
            + Box("78", " hidden=\"1\"", Secret) + Box("79", string.Empty, "Marmalade") + "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        (byte[] output, _) = Clean(WordFile("<w:p>" + group + "</w:p>"));
        AssertGone(output);
        Assert.Contains("Marmalade", Text(output, "word/document.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void Headers_of_custom_sheet_views_are_removed()
    {
        byte[] input = Xlsx("<sheetData/><customSheetViews><customSheetView guid=\"{11111111-1111-1111-1111-111111111111}\"><headerFooter><oddHeader>" + Secret + "</oddHeader></headerFooter></customSheetView></customSheetViews>", "<si><t/></si>");
        (byte[] output, _) = Clean(input);
        AssertGone(output);
    }

    [Fact]
    public void A_column_of_no_width_and_a_row_of_no_height_count_as_hidden()
    {
        byte[] input = Xlsx(
            "<cols><col min=\"2\" max=\"2\" width=\"0\" customWidth=\"1\"/></cols><sheetData><row r=\"1\"><c r=\"B1\" t=\"str\"><v>" + Secret + "</v></c></row><row r=\"2\" ht=\"0\" customHeight=\"1\"><c r=\"A2\" t=\"str\"><v>" + Secret + "</v></c></row></sheetData>",
            "<si><t/></si>");
        (byte[] output, _) = Clean(input);
        AssertGone(output);
    }

    [Theory]
    [InlineData("display:none")]
    [InlineData("position:absolute; visibility : hidden")]
    public void A_VML_shape_hidden_by_its_style_is_removed(string style)
    {
        string shape = "<w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape id=\"s\" style=\"" + style + "\"><v:textbox><w:txbxContent><w:p>" + Run(Secret) + "</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>";
        (byte[] output, _) = Clean(WordFile("<w:p>" + Run("Marmalade") + shape + "</w:p>"));
        AssertGone(output);
    }

    [Fact]
    public void A_simple_field_with_a_hidden_result_goes_with_its_instruction()
    {
        (byte[] output, _) = Clean(WordFile("<w:p>" + Run("Marmalade") + "<w:fldSimple w:instr=\" QUOTE " + Secret + " \"><w:r><w:rPr><w:vanish/></w:rPr><w:t>result</w:t></w:r></w:fldSimple></w:p>"));
        AssertGone(output);
    }

    [Fact]
    public void A_line_on_the_edge_of_the_slide_stays()
    {
        string line = Shape(string.Empty, "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"900000\" cy=\"0\"/></a:xfrm>", "Marmalade");
        (byte[] output, _) = Clean(Pptx(line, string.Empty));
        Assert.Contains("Marmalade", Text(output, "ppt/slides/slide1.xml"), StringComparison.Ordinal);
    }

    // ---- fixtures ----

    private const string Near = "<a:xfrm><a:off x=\"100\" y=\"100\"/><a:ext cx=\"900000\" cy=\"400000\"/></a:xfrm>";

    private static byte[] WordFile(string body, params (string Name, string Xml, string Relation, string Type)[] more)
    {
        var parts = new List<(string, string, string?)>
        {
            ("_rels/.rels", Relationships(Relationship("rId1", "officeDocument", "word/document.xml")), null),
            ("word/document.xml", "<w:document xmlns:w=\"" + W + "\" xmlns:r=\"" + R + "\"><w:body>" + body + "</w:body></w:document>", Word + "document.main+xml"),
            ("word/styles.xml", "<w:styles xmlns:w=\"" + W + "\"/>", Word + "styles+xml"),
        };
        var relations = new StringBuilder(Relationship("rIdS", "styles", "styles.xml"));
        for (int i = 0; i < more.Length; i++)
        {
            parts.Add((more[i].Name, more[i].Xml, more[i].Type));
            relations.Append(Relationship(i == 0 && more[i].Relation == "chart" ? "rIdC" : "rIdM" + i, more[i].Relation, more[i].Name["word/".Length..]));
        }

        parts.Add(("word/_rels/document.xml.rels", Relationships(relations.ToString()), null));
        return Package(parts);
    }

    private static byte[] Deck(string shapes, string slideRelationships, (string Id, string Type, string Target)? presentationRelationship, (string, string, string?)[] more)
    {
        string extra = presentationRelationship is { } p ? Relationship(p.Id, p.Type, p.Target) : string.Empty;
        var parts = new List<(string, string, string?)>
        {
            ("_rels/.rels", Relationships(Relationship("rId1", "officeDocument", "ppt/presentation.xml")), null),
            ("ppt/presentation.xml", "<p:presentation xmlns:p=\"" + P + "\" xmlns:r=\"" + R + "\"><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId1\"/></p:sldIdLst><p:sldSz cx=\"9144000\" cy=\"6858000\"/></p:presentation>", Pres + "presentation.main+xml"),
            ("ppt/_rels/presentation.xml.rels", Relationships(Relationship("rId1", "slide", "slides/slide1.xml") + extra), null),
            ("ppt/slides/slide1.xml", "<p:sld xmlns:p=\"" + P + "\" xmlns:a=\"" + A + "\" xmlns:r=\"" + R + "\"><p:cSld><p:spTree>" + shapes + "</p:spTree></p:cSld></p:sld>", Pres + "slide+xml"),
            ("ppt/slides/_rels/slide1.xml.rels", Relationships(slideRelationships), null),
        };
        parts.AddRange(more);
        return Package(parts);
    }
}
