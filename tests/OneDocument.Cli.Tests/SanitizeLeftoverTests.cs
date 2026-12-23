using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Inspection;

namespace RecursiveAI.OneDocument.Cli.Tests;

/// <summary>
/// Places where hidden text or leftovers could stay behind a clean report: every way a style reaches a run, the ZIP container around the
/// parts, content that nothing refers to, and places that are named as not checked.
/// </summary>
public partial class SanitizeLeftoverTests
{
    private const string Secret = "Quillfeather";
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Main = "application/vnd.openxmlformats-officedocument.";

    static SanitizeLeftoverTests()
    {
        Documents.DocumentFormats.Register(Formats.FormatRegistry.Default);
        Spreadsheets.SpreadsheetFormats.Register(Formats.FormatRegistry.Default);
        Presentations.PresentationFormats.Register(Formats.FormatRegistry.Default);
    }

    // ---- hidden text ----

    [Fact]
    public void Text_hidden_by_a_table_style_is_removed()
    {
        string body = "<w:p>" + Run("Marmalade") + "</w:p>" + Table("Gone", "<w:tr><w:tc><w:p>" + Run(Secret) + "</w:p></w:tc></w:tr>");
        AssertHidden(Docx(body, TableStyle("Gone", "<w:rPr><w:vanish/></w:rPr>")), "Marmalade");
    }

    [Fact]
    public void Text_hidden_by_a_region_of_a_based_on_table_style_is_removed_and_the_other_rows_stay()
    {
        string rows = "<w:tr><w:tc><w:p>" + Run(Secret) + "</w:p></w:tc></w:tr><w:sdt><w:sdtContent><w:tr><w:tc><w:p>" + Run("Marmalade") + "</w:p></w:tc></w:tr></w:sdtContent></w:sdt>";
        string styles = TableStyle("Base", "<w:tblStylePr w:type=\"firstRow\"><w:rPr><w:vanish/></w:rPr></w:tblStylePr>")
            + TableStyle("Derived", "<w:basedOn w:val=\"Base\"/>");
        AssertHidden(Docx(Table("Derived", rows, "<w:tblLook w:firstRow=\"1\"/>"), styles), "Marmalade");
    }

    [Theory]
    [InlineData("<w:docDefaults><w:rPrDefault><w:rPr><w:vanish/></w:rPr></w:rPrDefault></w:docDefaults>", "")]
    [InlineData("<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"N\"><w:rPr><w:vanish/></w:rPr></w:style>", "")]
    [InlineData("<w:style w:type=\"character\" w:default=\"1\" w:styleId=\"D\"><w:rPr><w:vanish/></w:rPr></w:style>", "")]
    [InlineData("<w:style w:type=\"paragraph\" w:styleId=\"L\"><w:link w:val=\"LC\"/></w:style><w:style w:type=\"character\" w:styleId=\"LC\"><w:link w:val=\"L\"/><w:rPr><w:vanish/></w:rPr></w:style>", "<w:rStyle w:val=\"L\"/>")]
    public void Text_hidden_by_a_default_or_linked_style_is_removed(string styles, string runStyle)
    {
        string visible = "<w:r><w:rPr><w:vanish w:val=\"0\"/></w:rPr><w:t>Marmalade</w:t></w:r>";
        AssertHidden(Docx("<w:p>" + visible + "<w:r><w:rPr>" + runStyle + "</w:rPr><w:t>" + Secret + "</w:t></w:r></w:p>", styles), "Marmalade");
    }

    [Fact]
    public void Two_style_levels_that_both_hide_leave_the_text_visible()
    {
        string styles = "<w:style w:type=\"paragraph\" w:styleId=\"H\"><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type=\"character\" w:styleId=\"C\"><w:rPr><w:vanish/></w:rPr></w:style>";
        byte[] input = Docx("<w:p><w:pPr><w:pStyle w:val=\"H\"/></w:pPr><w:r><w:rPr><w:rStyle w:val=\"C\"/></w:rPr><w:t>Marmalade</w:t></w:r></w:p>", styles);
        (byte[] output, SanitizeReport report) = Clean(input);
        Assert.Equal(SanitizeStatus.NothingFound, report.StatusOf(InspectionCategory.HiddenText));
        Assert.Contains("Marmalade", Text(output, "word/document.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void The_words_of_a_hidden_list_number_are_removed_and_the_counter_stays()
    {
        string numbering = "<w:numbering xmlns:w=\"" + W + "\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:lvlText w:val=\"" + Secret + " %1.\"/><w:rPr><w:vanish/></w:rPr></w:lvl></w:abstractNum></w:numbering>";
        byte[] input = Docx("<w:p>" + Run("Marmalade") + "</w:p>", string.Empty, ("word/numbering.xml", numbering, "numbering", "wordprocessingml.numbering+xml"));
        (byte[] output, SanitizeReport report) = Clean(input);
        Assert.Equal(SanitizeStatus.Removed, report.StatusOf(InspectionCategory.HiddenText));
        string xml = Text(output, "word/numbering.xml");
        Assert.DoesNotContain(Secret, xml, StringComparison.Ordinal);
        Assert.Contains("%1.", xml, StringComparison.Ordinal);
    }

    [Fact]
    public void A_math_run_that_says_it_is_shown_is_not_hidden_by_its_paragraph_style()
    {
        string math = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><w:rPr><w:vanish w:val=\"0\"/></w:rPr><m:t>Marmalade</m:t></m:r></m:oMath>";
        byte[] input = Docx("<w:p><w:pPr><w:pStyle w:val=\"H\"/></w:pPr>" + math + "</w:p>", "<w:style w:type=\"paragraph\" w:styleId=\"H\"><w:rPr><w:vanish/></w:rPr></w:style>");
        (byte[] output, _) = Clean(input);
        Assert.Contains("Marmalade", Text(output, "word/document.xml"), StringComparison.Ordinal);
    }

    // ---- the container ----

    [Theory]
    [InlineData("entry-comment")]
    [InlineData("extra-field")]
    [InlineData("archive-comment")]
    [InlineData("gap")]
    [InlineData("trailing")]
    [InlineData("stray-item")]
    [InlineData("folder-name")]
    public void Nothing_in_the_container_outside_the_parts_is_carried_over(string place)
    {
        byte[] input = Docx("<w:p>" + Run("Marmalade") + "</w:p>", string.Empty, leftover: place);
        Assert.True(input.AsSpan().IndexOf(Encoding.ASCII.GetBytes(Secret)) >= 0);
        (byte[] output, _) = Clean(input);
        AssertGone(output);
        Assert.Contains("Marmalade", Text(output, "word/document.xml"), StringComparison.Ordinal);

        // The same through the object model, then saved.
        using var document = Documents.Document.Open(new MemoryStream(input));
        document.Sanitize();
        using var saved = new MemoryStream();
        document.SaveAs(saved, OfficeFormat.Docx);
        AssertGone(saved.ToArray());
    }

    [Fact]
    public void Inspection_says_the_container_is_not_inspected()
    {
        InspectionReport report = Inspector.Inspect(new MemoryStream(Docx("<w:p/>", string.Empty, leftover: "entry-comment")));
        Assert.Contains(report.Notes, n => n.Contains("is not inspected", StringComparison.Ordinal));
    }

    [Fact]
    public void Every_report_says_that_comments_and_foreign_markup_are_not_checked()
    {
        InspectionReport report = Inspector.Inspect(new MemoryStream(Docx("<!-- note --><w:p/>", string.Empty)));
        Assert.Contains(report.Notes, n => n.Contains("XML comments, processing instructions and markup", StringComparison.Ordinal));
    }

    // ---- orphaned content ----

    [Fact]
    public void A_relationship_nothing_uses_does_not_keep_its_target()
    {
        byte[] input = Docx("<w:p>" + Run("Marmalade") + "</w:p>", string.Empty, extraRelationships:
            "<Relationship Id=\"rIdOld\" Type=\"" + R + "/hyperlink\" Target=\"https://example.invalid/" + Secret + "\" TargetMode=\"External\"/>");
        (byte[] output, SanitizeReport report) = Clean(input);
        AssertGone(output);
        Assert.Contains(report.Notes, n => n.Contains("nothing used", StringComparison.Ordinal));
    }

    [Fact]
    public void A_shared_string_no_cell_uses_is_emptied_and_the_used_ones_stay()
    {
        byte[] input = Xlsx("<sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>1</v></c></row></sheetData>", "<si><t>" + Secret + "</t></si><si><t>Marmalade</t></si>");
        (byte[] output, _) = Clean(input);
        AssertGone(output);
        Assert.Contains("<si></si><si><t>Marmalade</t></si>", Text(output, "xl/sharedStrings.xml").Replace("<si/>", "<si></si>", StringComparison.Ordinal), StringComparison.Ordinal);
    }

    [Fact]
    public void Strings_of_a_sheet_with_the_wrong_content_type_are_kept()
    {
        byte[] input = Xlsx("<sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row></sheetData>", "<si><t>Marmalade</t></si>", "spreadsheetml.unknown+xml");
        (byte[] output, _) = Clean(input);
        Assert.Contains("Marmalade", Text(output, "xl/sharedStrings.xml"), StringComparison.Ordinal);
    }

    // ---- not checked ----

    [Fact]
    public void Rows_hidden_by_default_are_reported_and_never_read_as_nothing_found()
    {
        byte[] input = Xlsx("<sheetFormatPr defaultRowHeight=\"15\" zeroHeight=\"1\"/><sheetData/>", "<si><t/></si>");
        (_, SanitizeReport report) = Clean(input);
        Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(InspectionCategory.HiddenRowsColumns));
    }

    [Fact]
    public void The_sheet_categories_of_a_binary_workbook_are_named_as_not_checked()
    {
        using var workbook = Spreadsheets.Workbook.Create();
        workbook.Sheets[0]["A1"].SetString("Marmalade");
        using var xlsb = new MemoryStream();
        workbook.SaveAs(xlsb, OfficeFormat.Xlsb);

        (_, SanitizeReport report) = Clean(xlsb.ToArray());

        Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(InspectionCategory.Comments));
        Assert.Contains(report.NotRemoved, n => n.Category == InspectionCategory.HiddenSheets && n.Code == "sanitize.not-checked");
        Assert.Contains(report.Before.Notes, n => n.Contains("Not checked", StringComparison.Ordinal));
    }

    // ---- presentations ----

    [Theory]
    [InlineData("rotated")]
    [InlineData("alternate-content")]
    [InlineData("inherited")]
    [InlineData("layout-placeholder")]
    public void Off_slide_content_is_found_however_its_box_is_given(string how)
    {
        string far = "<a:xfrm><a:off x=\"-9000000\" y=\"0\"/><a:ext cx=\"900000\" cy=\"400000\"/></a:xfrm>";
        string turned = "<a:xfrm rot=\"2700000\"><a:off x=\"-9000000\" y=\"0\"/><a:ext cx=\"900000\" cy=\"400000\"/></a:xfrm>";
        string near = "<a:xfrm><a:off x=\"100\" y=\"100\"/><a:ext cx=\"900000\" cy=\"400000\"/></a:xfrm>";
        string slide = Shape(string.Empty, near, "Marmalade");
        string layout = string.Empty;
        switch (how)
        {
            case "rotated":
                slide += Shape(string.Empty, turned, Secret);
                break;
            case "alternate-content":
                slide += "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"p\">" + Shape(string.Empty, far, Secret)
                    + "</mc:Choice><mc:Fallback>" + Shape(string.Empty, far, Secret) + "</mc:Fallback></mc:AlternateContent>";
                break;
            case "inherited":
                slide += Shape("<p:ph type=\"body\" idx=\"7\"/>", string.Empty, Secret);
                layout = Shape("<p:ph type=\"body\" idx=\"7\"/>", far, "Prompt");
                break;
            default:
                layout = Shape("<p:ph type=\"body\" idx=\"7\"/>", far, Secret);
                break;
        }

        (byte[] output, SanitizeReport report) = Clean(Pptx(slide, layout));

        Assert.Equal(SanitizeStatus.Removed, report.StatusOf(InspectionCategory.OffSlideContent));
        AssertGone(output);
        Assert.Contains("Marmalade", Text(output, "ppt/slides/slide1.xml"), StringComparison.Ordinal);
        if (how == "layout-placeholder")
        {
            // The box stays for the slides that inherit it.
            Assert.Contains("idx=\"7\"", Text(output, "ppt/slideLayouts/slideLayout1.xml"), StringComparison.Ordinal);
        }
    }

    // ---- fixtures ----

    private static (byte[] Output, SanitizeReport Report) Clean(byte[] input)
    {
        using var output = new MemoryStream();
        SanitizeReport report = Sanitizer.Sanitize(new MemoryStream(input), output);
        return (output.ToArray(), report);
    }

    private static void AssertHidden(byte[] input, string visible)
    {
        (byte[] output, SanitizeReport report) = Clean(input);
        Assert.Equal(SanitizeStatus.Removed, report.StatusOf(InspectionCategory.HiddenText));
        string xml = Text(output, "word/document.xml");
        Assert.DoesNotContain(Secret, xml, StringComparison.Ordinal);
        Assert.Contains(visible, xml, StringComparison.Ordinal);
    }

    private static void AssertGone(byte[] zip)
    {
        Assert.True(zip.AsSpan().IndexOf(Encoding.ASCII.GetBytes(Secret)) < 0, "the secret is in the container");
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        foreach (ZipArchiveEntry e in archive.Entries)
        {
            Assert.DoesNotContain(Secret, e.FullName, StringComparison.Ordinal);
            using var reader = new StreamReader(e.Open());
            Assert.DoesNotContain(Secret, reader.ReadToEnd(), StringComparison.Ordinal);
        }
    }

    private static string Text(byte[] zip, string name)
    {
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.GetEntry(name)!.Open());
        return reader.ReadToEnd();
    }

    private static string Run(string text) => "<w:r><w:t>" + text + "</w:t></w:r>";

    private static string Table(string style, string rows, string look = "") =>
        "<w:tbl><w:tblPr><w:tblStyle w:val=\"" + style + "\"/>" + look + "</w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>" + rows + "</w:tbl><w:p/>";

    private static string TableStyle(string id, string content) => "<w:style w:type=\"table\" w:styleId=\"" + id + "\">" + content + "</w:style>";

    private static string Relationships(string content) => "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + content + "</Relationships>";

    private static string Relationship(string id, string type, string target) => "<Relationship Id=\"" + id + "\" Type=\"" + R + "/" + type + "\" Target=\"" + target + "\"/>";

    private static byte[] Package(List<(string Name, string Xml, string? ContentType)> parts, string leftover = "")
    {
        var types = new StringBuilder("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>");
        foreach ((string name, _, string? type) in parts)
        {
            if (type is not null)
            {
                types.Append("<Override PartName=\"/").Append(name).Append("\" ContentType=\"").Append(type.StartsWith("application/", StringComparison.Ordinal) ? string.Empty : Main).Append(type).Append("\"/>");
            }
        }

        var items = new List<(string, string)> { ("[Content_Types].xml", types.Append("</Types>").ToString()) };
        items.AddRange(parts.Select(p => (p.Name, p.Xml)));
        return Zip(items, leftover);
    }

    private static byte[] Docx(string body, string styles, (string Name, string Xml, string Relation, string Type)? more = null, string leftover = "", string extraRelationships = "")
    {
        string relations = Relationship("rIdS", "styles", "styles.xml") + extraRelationships;
        var parts = new List<(string, string, string?)>
        {
            ("_rels/.rels", Relationships(Relationship("rId1", "officeDocument", "word/document.xml")), null),
            ("word/document.xml", "<w:document xmlns:w=\"" + W + "\"><w:body>" + body + "</w:body></w:document>", "wordprocessingml.document.main+xml"),
            ("word/styles.xml", "<w:styles xmlns:w=\"" + W + "\">" + styles + "</w:styles>", "wordprocessingml.styles+xml"),
        };
        if (more is { } m)
        {
            parts.Add((m.Name, m.Xml, m.Type));
            relations += Relationship("rIdM", m.Relation, m.Name["word/".Length..]);
        }

        parts.Add(("word/_rels/document.xml.rels", Relationships(relations), null));
        return Package(parts, leftover);
    }

    private static byte[] Xlsx(string sheet, string strings, string sheetType = "spreadsheetml.worksheet+xml") => Package(
    [
        ("_rels/.rels", Relationships(Relationship("rId1", "officeDocument", "xl/workbook.xml")), null),
        ("xl/workbook.xml", "<workbook xmlns=\"" + S + "\" xmlns:r=\"" + R + "\"><sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>", "spreadsheetml.sheet.main+xml"),
        ("xl/_rels/workbook.xml.rels", Relationships(Relationship("rId1", "worksheet", "worksheets/sheet1.xml") + Relationship("rId2", "sharedStrings", "sharedStrings.xml")), null),
        ("xl/worksheets/sheet1.xml", "<worksheet xmlns=\"" + S + "\">" + sheet + "</worksheet>", sheetType),
        ("xl/sharedStrings.xml", "<sst xmlns=\"" + S + "\">" + strings + "</sst>", "spreadsheetml.sharedStrings+xml"),
    ]);

    private static string Shape(string placeholder, string xfrm, string text) =>
        "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"s\"/><p:cNvSpPr/><p:nvPr>" + placeholder + "</p:nvPr></p:nvSpPr><p:spPr>" + xfrm
        + "</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>" + text + "</a:t></a:r></a:p></p:txBody></p:sp>";

    private static byte[] Pptx(string slide, string layout)
    {
        static string Surface(string root, string shapes) =>
            "<p:" + root + " xmlns:p=\"" + P + "\" xmlns:a=\"" + A + "\" xmlns:r=\"" + R + "\"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" + shapes + "</p:spTree></p:cSld></p:" + root + ">";

        return Package(
        [
            ("_rels/.rels", Relationships(Relationship("rId1", "officeDocument", "ppt/presentation.xml")), null),
            ("ppt/presentation.xml", "<p:presentation xmlns:p=\"" + P + "\" xmlns:r=\"" + R + "\"><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId1\"/></p:sldIdLst><p:sldSz cx=\"9144000\" cy=\"6858000\"/></p:presentation>", "presentationml.presentation.main+xml"),
            ("ppt/_rels/presentation.xml.rels", Relationships(Relationship("rId1", "slide", "slides/slide1.xml")), null),
            ("ppt/slides/slide1.xml", Surface("sld", slide), "presentationml.slide+xml"),
            ("ppt/slides/_rels/slide1.xml.rels", Relationships(Relationship("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")), null),
            ("ppt/slideLayouts/slideLayout1.xml", Surface("sldLayout", layout), "presentationml.slideLayout+xml"),
        ]);
    }

    // A stored (uncompressed) zip written by hand, so that comments, extra fields and stray bytes can be put exactly where wanted.
    private static byte[] Zip(List<(string Name, string Content)> items, string leftover)
    {
        byte[] secret = Encoding.ASCII.GetBytes(Secret);
        if (leftover == "stray-item")
        {
            items.Add(("notes/" + "old", Secret));
        }
        else if (leftover == "folder-name")
        {
            items.Add((Secret + "/", string.Empty));
        }

        var zip = new MemoryStream();
        var directory = new MemoryStream();
        for (int i = 0; i < items.Count; i++)
        {
            byte[] name = Encoding.ASCII.GetBytes(items[i].Name);
            byte[] data = Encoding.UTF8.GetBytes(items[i].Content);
            byte[] extra = leftover == "extra-field" && i == 0 ? [0x6B, 0x6B, (byte)secret.Length, 0, .. secret] : [];
            byte[] comment = leftover == "entry-comment" && i == 0 ? secret : [];
            uint crc = Crc(data);
            if (leftover == "gap" && i == 1)
            {
                zip.Write(secret);
            }

            uint offset = (uint)zip.Position;
            var local = new byte[30];
            BinaryPrimitives.WriteUInt32LittleEndian(local, 0x04034B50);
            BinaryPrimitives.WriteUInt16LittleEndian(local.AsSpan(4), 20);
            BinaryPrimitives.WriteUInt32LittleEndian(local.AsSpan(14), crc);
            BinaryPrimitives.WriteUInt32LittleEndian(local.AsSpan(18), (uint)data.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(local.AsSpan(22), (uint)data.Length);
            BinaryPrimitives.WriteUInt16LittleEndian(local.AsSpan(26), (ushort)name.Length);
            BinaryPrimitives.WriteUInt16LittleEndian(local.AsSpan(28), (ushort)extra.Length);
            zip.Write(local);
            zip.Write(name);
            zip.Write(extra);
            zip.Write(data);

            var central = new byte[46];
            BinaryPrimitives.WriteUInt32LittleEndian(central, 0x02014B50);
            BinaryPrimitives.WriteUInt16LittleEndian(central.AsSpan(4), 20);
            local.AsSpan(4, 26).CopyTo(central.AsSpan(6));
            BinaryPrimitives.WriteUInt16LittleEndian(central.AsSpan(32), (ushort)comment.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(central.AsSpan(42), offset);
            directory.Write(central);
            directory.Write(name);
            directory.Write(extra);
            directory.Write(comment);
        }

        uint start = (uint)zip.Position;
        directory.WriteTo(zip);
        var end = new byte[22];
        BinaryPrimitives.WriteUInt32LittleEndian(end, 0x06054B50);
        BinaryPrimitives.WriteUInt16LittleEndian(end.AsSpan(8), (ushort)items.Count);
        BinaryPrimitives.WriteUInt16LittleEndian(end.AsSpan(10), (ushort)items.Count);
        BinaryPrimitives.WriteUInt32LittleEndian(end.AsSpan(12), (uint)directory.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(end.AsSpan(16), start);
        BinaryPrimitives.WriteUInt16LittleEndian(end.AsSpan(20), (ushort)(leftover == "archive-comment" ? secret.Length : 0));
        zip.Write(end);
        if (leftover is "archive-comment" or "trailing")
        {
            zip.Write(secret);
        }

        return zip.ToArray();
    }

    private static uint Crc(byte[] data)
    {
        uint crc = uint.MaxValue;
        foreach (byte b in data)
        {
            crc ^= b;
            for (int i = 0; i < 8; i++)
            {
                crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320 : crc >> 1;
            }
        }

        return ~crc;
    }
}
