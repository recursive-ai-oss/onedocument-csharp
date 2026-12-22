using System.Text;
using System.Xml;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Rtf;
using RecursiveAI.OneDocument.Tests.Markup;

namespace RecursiveAI.OneDocument.Documents.Tests;

/// <summary>A value from a document stays a value wherever the HTML writer puts it.</summary>
public class HtmlEscapingTests
{
    static HtmlEscapingTests() => DocumentFormats.Register(RecursiveAI.OneDocument.Formats.FormatRegistry.Default);

    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");

    private static Document Docx(string body, string? styles = null, Action<OpcPackage>? more = null)
    {
        var p = OpcPackage.Create(OfficeLimits.Default);
        p.SetRelationships(null, [new Relationship("rId1", Rel + "officeDocument", "word/document.xml")]);
        p.AddPart("/word/document.xml", Wml + "document.main+xml", Encoding.UTF8.GetBytes(
            "<w:document xmlns:w=\"" + TestDocs.WNs + "\" xmlns:r=\"" + TestDocs.RNs + "\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><w:body>" + body + "</w:body></w:document>"));
        var links = new List<Relationship> { new("rId5", Rel + "image", "media/a.png") };
        p.AddPart("/word/media/a.png", "image/png", Png);
        if (styles is not null)
        {
            links.Add(new Relationship("rId6", Rel + "styles", "styles.xml"));
            p.AddPart("/word/styles.xml", Wml + "styles+xml", Encoding.UTF8.GetBytes("<w:styles xmlns:w=\"" + TestDocs.WNs + "\">" + styles + "</w:styles>"));
        }

        p.SetRelationships("/word/document.xml", links);
        more?.Invoke(p);
        return Document.FromPackage(p);
    }

    private static string Fonts(string name) => "<w:rFonts w:ascii=\"" + HtmlShape.Attr(name) + "\"/>";

    // The three places a font name is read from: the document defaults and a style (both written in the style element) and a run.
    private static Document FontDocument(string name, string where)
    {
        string run = where == "run" ? "<w:rPr>" + Fonts(name) + "</w:rPr>" : string.Empty;
        string styles = where switch
        {
            "defaults" => "<w:docDefaults><w:rPrDefault><w:rPr>" + Fonts(name) + "</w:rPr></w:rPrDefault></w:docDefaults>",
            "style" => "<w:style w:type=\"paragraph\" w:styleId=\"A\"><w:rPr>" + Fonts(name) + "<w:color w:val=\"FF0000\"/></w:rPr></w:style>",
            _ => string.Empty,
        };
        return Docx("<w:p><w:pPr><w:pStyle w:val=\"A\"/></w:pPr><w:r>" + run + "<w:t>t</w:t></w:r></w:p>", styles.Length > 0 ? styles : null);
    }

    private static void CheckFont(Func<string, string> html, string name)
    {
        var strings = new List<string>();
        Assert.Equal(HtmlShape.Of(html("Name")), HtmlShape.Of(html(name), strings));
        Assert.Equal([HtmlShape.Written(name)], strings);
    }

    [Theory]
    [InlineData("defaults")]
    [InlineData("style")]
    [InlineData("run")]
    public void A_docx_font_name_is_one_css_string(string where)
    {
        foreach (string name in HtmlShape.Hostile)
        {
            CheckFont(n =>
            {
                using Document d = FontDocument(n, where);
                return d.ToHtml();
            }, name);
        }
    }

    [Fact]
    public void A_font_name_in_word_2003_xml_is_one_css_string()
    {
        foreach (string name in HtmlShape.Hostile)
        {
            CheckFont(n =>
            {
                string xml = "<?xml version=\"1.0\"?><w:wordDocument xmlns:w=\"http://schemas.microsoft.com/office/word/2003/wordml\"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii=\"" +
                    HtmlShape.Attr(n) + "\"/></w:rPr><w:t>x</w:t></w:r></w:p></w:body></w:wordDocument>";
                using Document d = Document.Open(new MemoryStream(Encoding.UTF8.GetBytes(xml)));
                return d.ToHtml();
            }, name);
        }
    }

    // A font name in RTF ends at the first semicolon, and braces and backslashes are written as escapes.
    private static byte[] RtfWithFont(string name)
    {
        var sb = new StringBuilder();
        foreach (char c in name.Replace(";", string.Empty, StringComparison.Ordinal))
        {
            sb.Append(c is '\\' or '{' or '}' ? "\\" + c : c is >= ' ' and <= '~' ? c.ToString() : "\\u" + (short)c + "?");
        }

        return Encoding.ASCII.GetBytes(@"{\rtf1\ansi\deff0{\fonttbl{\f0\fnil Plain;}{\f1\fswiss " + sb + @";}}\f0 usual usual usual \f1 other\par}");
    }

    [Fact]
    public void Rtf_converted_to_a_document_keeps_a_font_name_one_css_string()
    {
        foreach (string name in HtmlShape.Hostile.Concat(HtmlShape.HostileBeyondXml))
        {
            using Document d = Document.Open(new MemoryStream(RtfWithFont(name)));
            var strings = new List<string>();
            HtmlShape.Of(d.ToHtml(), strings);
            Assert.All(strings, static s => Assert.DoesNotContain('\0', s));
        }
    }

    [Fact]
    public void Rtf_to_html_writes_a_font_name_as_one_css_string()
    {
        foreach (string name in HtmlShape.Hostile.Concat(HtmlShape.HostileBeyondXml))
        {
            RtfHtmlResult result = RtfHtmlConverter.Convert(RtfWithFont(name));
            var strings = new List<string>();
            Assert.Equal(HtmlShape.Of(RtfHtmlConverter.Convert(RtfWithFont("Name")).Html), HtmlShape.Of(result.Html, strings));
            string font = Assert.Single(strings, static s => s != "Plain");
            Assert.DoesNotContain("\uD800", font.Replace("\U0001F600", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Odt_and_html_import_then_export_add_nothing()
    {
        foreach (string name in HtmlShape.Hostile)
        {
            using (Document source = FontDocument(name, "run"))
            {
                using var odt = new MemoryStream();
                source.SaveAs(odt, OfficeFormat.Odt);
                odt.Position = 0;
                using Document back = Document.Open(odt);
                HtmlShape.Of(back.ToHtml());
            }

            string css = string.Concat(name.Select(static c => "\\" + ((int)c).ToString("x", System.Globalization.CultureInfo.InvariantCulture) + " "));
            using Document page = Document.FromHtml("<p><span style=\"font-family:&quot;" + css + "&quot;\">x</span></p><p><span style=\"font-family:" + HtmlShape.Attr(name) + "\">y</span></p>");
            HtmlShape.Of(page.ToHtml());
            using Document markdown = Document.ParseMarkdown("<span style=\"font-family:" + HtmlShape.Attr(name) + "\">x</span>\n\n`" + name.ReplaceLineEndings(" ") + "`\n");
            HtmlShape.Of(markdown.ToHtml());
        }
    }

    private static void CheckShape(Func<string, Document> make, Func<string, string>? normalize = null)
    {
        using Document benign = make("Name");
        normalize ??= static s => s;
        string expected = normalize(HtmlShape.Of(benign.ToHtml()));
        foreach (string value in HtmlShape.Hostile)
        {
            using Document d = make(value);
            Assert.Equal(expected, normalize(HtmlShape.Of(d.ToHtml())));
        }
    }

    [Fact]
    public void Text_stays_text()
    {
        CheckShape(v => Docx("<w:p><w:r><w:t xml:space=\"preserve\">" + HtmlShape.Attr(v) + "</w:t></w:r></w:p>"));
    }

    [Fact]
    public void Title_and_metadata_stay_values() => CheckShape(v =>
    {
        Document d = Docx("<w:p/>");
        d.Properties.Core.Title = v;
        d.Properties.Core.Creator = v;
        d.Properties.Core.Description = v;
        d.Properties.Core.Keywords = v;
        return d;
    });

    [Fact]
    public void Language_tags_stay_values() => CheckShape(v => Docx(
        "<w:p><w:r><w:rPr><w:lang w:val=\"" + HtmlShape.Attr(v) + "-run\"/></w:rPr><w:t>t</w:t></w:r></w:p>",
        "<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val=\"" + HtmlShape.Attr(v) + "\"/></w:rPr></w:rPrDefault></w:docDefaults>"));

    [Fact]
    public void Style_ids_become_class_names_and_bookmarks_and_anchors_stay_values() => CheckShape(v =>
    {
        string a = HtmlShape.Attr(v);
        return Docx(
            "<w:p><w:pPr><w:pStyle w:val=\"" + a + "\"/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"" + a + "\"/><w:r><w:t>t</w:t></w:r></w:p>" +
            "<w:bookmarkStart w:id=\"2\" w:name=\"" + a + "b\"/><w:p><w:hyperlink w:anchor=\"" + a + "\"><w:r><w:rPr><w:rStyle w:val=\"" + a + "c\"/></w:rPr><w:t>go</w:t></w:r></w:hyperlink></w:p>",
            "<w:style w:type=\"paragraph\" w:styleId=\"" + a + "\"><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:style><w:style w:type=\"character\" w:styleId=\"" + a + "c\"><w:rPr><w:b/></w:rPr></w:style>");
    }, static shape => System.Text.RegularExpressions.Regex.Replace(shape, "s-[A-Za-z0-9_-]*", "s-X").Replace("<a href>\n", string.Empty, StringComparison.Ordinal));

    [Fact]
    public void Alternate_text_stays_a_value() => CheckShape(v => Docx(
        "<w:p><w:r><w:drawing><wp:inline><wp:docPr id=\"1\" name=\"p\" descr=\"" + HtmlShape.Attr(v) + "\"/><a:blip r:embed=\"rId5\"/></wp:inline></w:drawing></w:r></w:p>"));

    // Values the writer takes as numbers, colours or keywords: what is not one is not written.
    [Fact]
    public void Numbers_colours_and_keywords_are_never_copied_from_the_file()
    {
        foreach (string v in HtmlShape.Hostile)
        {
            string a = HtmlShape.Attr(v);
            string at(string element) => "<w:" + element + " w:val=\"" + a + "\"/>";
            string border = "<w:top w:val=\"" + a + "\" w:sz=\"" + a + "\" w:color=\"" + a + "\"/>";
            string body = "<w:p><w:pPr>" + at("jc") + "<w:ind w:left=\"" + a + "\"/><w:spacing w:before=\"" + a + "\" w:line=\"" + a + "\" w:lineRule=\"" + a + "\"/><w:shd w:fill=\"" + a + "\"/><w:pBdr>" + border +
                "</w:pBdr></w:pPr><w:r><w:rPr>" + at("sz") + at("color") + at("highlight") + at("vertAlign") + at("u") + "<w:shd w:fill=\"" + a + "\"/></w:rPr><w:t>t</w:t></w:r></w:p>" +
                "<w:tbl><w:tblPr><w:tblW w:type=\"" + a + "\" w:w=\"" + a + "\"/>" + at("jc") + "<w:tblBorders>" + border + "</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w=\"" + a + "\"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val=\"" + a +
                "\"/></w:trPr><w:tc><w:tcPr>" + at("gridSpan") + at("vAlign") + "<w:shd w:fill=\"" + a + "\"/><w:tcMar><w:top w:w=\"" + a + "\"/></w:tcMar></w:tcPr><w:p/></w:tc></w:tr></w:tbl>";
            using Document d = Docx(body);
            string html = d.ToHtml();
            HtmlShape.Of(html);
            Assert.DoesNotContain("alert", html, StringComparison.Ordinal);
            Assert.DoesNotContain("e.example", html, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void List_formats_and_bullet_text_are_keywords()
    {
        foreach (string v in HtmlShape.Hostile)
        {
            string a = HtmlShape.Attr(v);
            using Document d = Docx("<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>t</w:t></w:r></w:p>", more: p =>
            {
                p.AddPart("/word/numbering.xml", Wml + "numbering+xml", Encoding.UTF8.GetBytes("<w:numbering xmlns:w=\"" + TestDocs.WNs + "\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"" + a +
                    "\"/><w:lvlText w:val=\"" + a + "\"/><w:start w:val=\"" + a + "\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>"));
                p.SetRelationships("/word/document.xml", [new Relationship("rId9", Rel + "numbering", "numbering.xml")]);
            });
            string html = d.ToHtml();
            HtmlShape.Of(html);
            Assert.DoesNotContain("alert", html, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void A_template_value_stays_text_and_injected_markup_adds_no_active_content()
    {
        foreach (string v in HtmlShape.Hostile)
        {
            using Document d = TestDocs.Open("<w:p><w:r><w:t>{{ v }}</w:t></w:r></w:p><w:p><w:r><w:t>{% html h %}</w:t></w:r></w:p><w:p><w:r><w:t>{% markdown m %}</w:t></w:r></w:p>");
            Template.Render(d, new Dictionary<string, object?> { ["v"] = v, ["h"] = "<p style=\"font-family:" + HtmlShape.Attr(v) + "\">" + v + "</p>", ["m"] = v });
            HtmlShape.Of(d.ToHtml());
        }
    }

    [Fact]
    public void The_page_parses_back_with_the_same_names_when_saved_to_a_stream()
    {
        using Document d = FontDocument("</style><script>alert(1)</script>", "defaults");
        using var ms = new MemoryStream();
        d.SaveAs(ms, OfficeFormat.Html);
        Assert.DoesNotContain("<script", Encoding.UTF8.GetString(ms.ToArray()), StringComparison.OrdinalIgnoreCase);
    }
}
