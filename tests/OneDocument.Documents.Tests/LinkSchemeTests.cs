using System.Text;
using System.Xml;
using RecursiveAI.OneDocument.Documents.Markdown;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Rtf;
using RecursiveAI.OneDocument.Tests.Links;
using OneHtmlDocument = RecursiveAI.OneHtml.Document;

namespace RecursiveAI.OneDocument.Documents.Tests;

/// <summary>Only known kinds of address come out of the HTML and Markdown writers, whatever the document holds.</summary>
public class LinkSchemeTests
{
    static LinkSchemeTests() => DocumentFormats.Register(RecursiveAI.OneDocument.Formats.FormatRegistry.Default);

    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";

    private static IEnumerable<string> All => LinkCases.Refused.Concat(LinkCases.Literal).Concat(LinkCases.Kept);

    private static string Attr(string v) => v.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;").Replace("\t", "&#9;").Replace("\n", "&#10;").Replace("\r", "&#13;");

    private static string Rtf(string url)
    {
        var sb = new StringBuilder();
        foreach (char c in url.Replace("\\", "\\\\"))
        {
            sb.Append(c is '\\' or '{' or '}' ? "\\" + c : c is >= ' ' and <= '~' ? c.ToString() : c < ' ' || c == '\u007F' ? "\\'" + ((int)c).ToString("x2", System.Globalization.CultureInfo.InvariantCulture) : "\\u" + (short)c + "?");
        }

        return @"{\rtf1\ansi\deff0{\fonttbl{\f0\fnil Arial;}}{\field{\*\fldinst HYPERLINK """ + sb + @"""}{\fldrslt label}}\par}";
    }

    private static Document Docx(string body, IEnumerable<Relationship>? links = null, Action<OpcPackage>? more = null)
    {
        var p = OpcPackage.Create(OfficeLimits.Default);
        p.SetRelationships(null, [new Relationship("rId1", Rel + "officeDocument", "word/document.xml")]);
        p.AddPart("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", Encoding.UTF8.GetBytes(
            "<w:document xmlns:w=\"" + TestDocs.WNs + "\" xmlns:r=\"" + TestDocs.RNs + "\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><w:body>" + body + "</w:body></w:document>"));
        more?.Invoke(p);
        if (links is not null)
        {
            p.SetRelationships("/word/document.xml", [.. links]);
        }

        return Document.FromPackage(p);
    }

    private static string Run(string text) => "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    // A link three ways: a relationship, a simple field and a complex field.
    private static Document Linked(string url)
    {
        string instr = Attr("HYPERLINK \"" + url + "\"");
        return Docx(
            "<w:p><w:hyperlink r:id=\"rId7\">" + Run("one") + "</w:hyperlink></w:p>" +
            "<w:p><w:fldSimple w:instr=\"" + instr + "\">" + Run("two") + "</w:fldSimple></w:p>" +
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">" + instr + "</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            Run("three") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            "<w:tbl><w:tr><w:tc><w:p><w:hyperlink r:id=\"rId7\">" + Run("four") + "</w:hyperlink></w:p></w:tc></w:tr></w:tbl>",
            [new Relationship("rId7", Rel + "hyperlink", url, RelationshipTargetMode.External)]);
    }

    private static bool XmlText(string s) => s.All(static c => XmlConvert.IsXmlChar(c));

    private static string MarkdownHtml(string markdown) => MdHtml.Render(MarkdownParser.Parse(markdown, MarkdownParserOptions.Gfm).Root, gfm: true);

    private static void Check(Document d, string what)
    {
        LinkChecks.Safe(d.ToHtml(), file: false);
        string md = d.ToMarkdown();
        try
        {
            LinkChecks.Safe(MarkdownHtml(md));
        }
        catch (Xunit.Sdk.XunitException e)
        {
            Assert.Fail(what + " -> " + md + "\n" + e.Message);
        }
    }

    // What 1.0.2 linked and what it did not, format by format: HTML of a document never linked a file address.
    [Theory]
    [InlineData("http://a.example/x", true, true)]
    [InlineData("mailto:a@example.com", true, true)]
    [InlineData("file:///C:/dir/a.docx", false, true)]
    [InlineData(@"\\host\share\a.docx", true, true)]
    [InlineData("//host/share/a.docx", true, true)]
    [InlineData("javascript:alert(1)", false, false)]
    [InlineData("vbscript:x", false, false)]
    [InlineData("data:text/html,x", false, false)]
    public void Each_format_links_what_it_linked_before(string url, bool html, bool markdown)
    {
        using Document d = Docx("<w:p><w:hyperlink r:id=\"rId7\">" + Run("label") + "</w:hyperlink></w:p>", [new Relationship("rId7", Rel + "hyperlink", url, RelationshipTargetMode.External)]);
        Assert.Equal(html ? "<a href=\"" + url + "\">" : null, System.Text.RegularExpressions.Regex.Match(d.ToHtml(), "<a [^>]*>") is { Success: true } m ? m.Value : null);
        Assert.Equal(markdown ? "[label](" + url.Replace("\\", "\\\\") + ")" : "label", d.ToMarkdown().Trim().Replace("\\(", "(", StringComparison.Ordinal).Replace("\\)", ")", StringComparison.Ordinal));

        // RTF's own HTML converter linked file addresses, and still does.
        string converted = RtfHtmlConverter.Convert(Encoding.ASCII.GetBytes(Rtf(url))).Html;
        Assert.Equal(markdown, converted.Contains("<a href=\"", StringComparison.Ordinal));
    }

    // A backslash before the first colon, or nothing but spaces: document HTML linked neither, the other writers both.
    [Theory]
    [InlineData(@"\\srv\d:x", true)]
    [InlineData(@"javascript\:alert(1)", true)]
    [InlineData(@"x\y:z", true)]
    [InlineData(@"\javascript:x", true)]
    [InlineData(@"ab\:c", true)]
    [InlineData("\u00a0\\a:b", true)]
    [InlineData("\u00a0", false)]
    public void Document_html_refuses_what_it_refused_before(string url, bool markdown)
    {
        using Document d = Docx("<w:p><w:hyperlink r:id=\"rId7\">" + Run("label") + "</w:hyperlink></w:p>", [new Relationship("rId7", Rel + "hyperlink", url, RelationshipTargetMode.External)]);
        Assert.DoesNotContain("<a ", d.ToHtml(), StringComparison.Ordinal);
        if (markdown)
        {
            Assert.StartsWith("[label](", d.ToMarkdown(), StringComparison.Ordinal);
            Assert.Contains("<a href=\"", RtfHtmlConverter.Convert(Encoding.ASCII.GetBytes(Rtf(url))).Html, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Rtf_to_html_writes_only_known_addresses()
    {
        foreach (string url in All)
        {
            string html = RtfHtmlConverter.Convert(Encoding.ASCII.GetBytes(Rtf(url))).Html;
            LinkChecks.Safe(html);
            Assert.Contains("label", html, StringComparison.Ordinal);
            // The reader drops \u characters inside a field instruction and keeps their fallback, so what it checks is another string.
            if (LinkCases.Refused.Contains(url) && url.All(static c => c <= '\u007F'))
            {
                Assert.False(html.Contains("<a ", StringComparison.Ordinal), url + " -> " + html);
            }

            if (LinkCases.Kept.Contains(url))
            {
                Assert.Contains("<a href=\"" + url.Replace("&", "&amp;") + "\">", html, StringComparison.Ordinal);
            }
        }
    }

    [Fact]
    public void Rtf_document_to_html_and_markdown()
    {
        foreach (string url in All)
        {
            using Document d = Document.Open(new MemoryStream(Encoding.ASCII.GetBytes(Rtf(url))));
            Check(d, url);
        }
    }

    [Fact]
    public void Docx_links_and_fields_to_html_and_markdown()
    {
        foreach (string url in All.Where(XmlText))
        {
            using Document d = Linked(url);
            Check(d, url);
            if (LinkCases.Refused.Contains(url))
            {
                string html = d.ToHtml();
                Assert.DoesNotContain("<a ", html, StringComparison.Ordinal);
                Assert.True(d.ExportLoss!.CountOf("loss.html-unsafe-link") >= 1, url);
                foreach (string label in new[] { "one", "two", "three", "four" })
                {
                    Assert.Contains(label, html, StringComparison.Ordinal);
                }

                string md = d.ToMarkdown();
                Assert.DoesNotContain("](", md, StringComparison.Ordinal);
                Assert.True(d.ExportLoss!.CountOf("loss.markdown-unsafe-link") >= 1, url);
            }
        }
    }

    [Fact]
    public void Known_addresses_are_written_as_before()
    {
        using Document d = Linked("https://example.com/a?b=1&c=2");
        Assert.Contains("<a href=\"https://example.com/a?b=1&amp;c=2\">one</a>", d.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("[one](https://example.com/a?b=1&c=2)", d.ToMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void Odt_and_word_2003_xml_to_html_and_markdown()
    {
        foreach (string url in All.Where(XmlText))
        {
            using (Document source = Linked(url))
            {
                using var odt = new MemoryStream();
                source.SaveAs(odt, OfficeFormat.Odt);
                odt.Position = 0;
                using Document back = Document.Open(odt);
                Check(back, url);
            }

            string xml = "<?xml version=\"1.0\"?><?mso-application progid=\"Word.Document\"?><w:wordDocument xmlns:w=\"http://schemas.microsoft.com/office/word/2003/wordml\">" +
                "<w:body><w:p><w:hlink w:dest=\"" + Attr(url) + "\"><w:r><w:t>x</w:t></w:r></w:hlink></w:p></w:body></w:wordDocument>";
            using Document old = Document.Open(new MemoryStream(Encoding.UTF8.GetBytes(xml)));
            Check(old, url);
        }
    }

    [Fact]
    public void Html_import_then_export()
    {
        // Here the input's own character references are decoded first, by the HTML parser.
        string[] encoded = ["&#106;avascript:alert(1)", "&#x6A;avascript:alert(1)", "javascript&colon;alert(1)", "java&Tab;script:alert(1)", "&sol;&bsol;evil.example", "&bsol;&sol;evil.example"];
        foreach (string url in encoded.Concat(All.Where(XmlText).Select(Attr)))
        {
            using Document d = Document.FromHtml("<p><a href=\"" + url + "\">label</a></p><p><img src=\"" + url + "\" alt=\"pic\"></p><table><tr><td><a href=\"" + url + "\">c</a></td></tr></table>");
            Check(d, url);
            if (encoded.Contains(url))
            {
                Assert.DoesNotContain("<a ", d.ToHtml(), StringComparison.Ordinal);
            }
        }
    }

    [Fact]
    public void Markdown_import_then_export()
    {
        foreach (string url in All.Where(u => XmlText(u) && u.IndexOfAny(['\n', '\r']) < 0))
        {
            string angled = "<" + url.Replace("\\", "\\\\").Replace("<", "\\<").Replace(">", "\\>") + ">";
            using Document d = Document.ParseMarkdown("[label](" + angled + ") ![pic](" + angled + ")\n\n<" + url + ">\n");
            Check(d, url);
        }

        using Document entity = Document.ParseMarkdown("[label](&#106;avascript:alert(1)) <a href=\"javascript:alert(1)\">x</a>\n");
        Assert.DoesNotContain("<a ", entity.ToHtml(), StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_text_from_the_document_stays_text()
    {
        string tag = Attr("<img src=x onerror=alert(1)> [y](javascript:alert(1))");
        string code = "<w:r><w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/></w:rPr><w:t>a|" + tag + "</w:t></w:r>";
        using Document d = Docx(
            "<w:tbl><w:tr><w:tc><w:p>" + Run("h") + "</w:p></w:tc></w:tr><w:tr><w:tc><w:p>" + code + "</w:p></w:tc></w:tr>" +
            "<w:tr><w:tc><w:p><w:hyperlink r:id=\"rId7\">" + Run("l") + "</w:hyperlink></w:p></w:tc></w:tr></w:tbl>" +
            "<w:p>" + code + "<w:hyperlink r:id=\"rId8\">" + Run("tick") + "</w:hyperlink>" + code + "</w:p>",
            [
                new Relationship("rId7", Rel + "hyperlink", "http://x.example/| [b](javascript:alert(1))", RelationshipTargetMode.External),
                new Relationship("rId8", Rel + "hyperlink", "http://x.example/`", RelationshipTargetMode.External),
            ]);
        d.Properties.Core.Title = "<img src=x onerror=alert(1)> [t](javascript:alert(1))";
        string md = d.ToMarkdown();
        int body = md.IndexOf("\n---\n", StringComparison.Ordinal) + 5;
        LinkChecks.Safe(MarkdownHtml(md[body..]));
        LinkChecks.Safe(MarkdownHtml(md));

        using Document again = Document.ParseMarkdown(md);
        Assert.Equal(d.Properties.Core.Title, again.Properties.Core.Title);
    }

    [Fact]
    public void Svg_pictures_are_not_embedded_and_font_names_stay_names()
    {
        string font = Attr("x</style><script>alert(1)</script>\nurl(javascript:alert(1))\\");
        using Document d = Docx(
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"" + font + "\"/></w:rPr><w:t>t</w:t></w:r></w:p>" +
            "<w:p><w:r><w:drawing><a:blip r:embed=\"rId5\"/></w:drawing></w:r></w:p>",
            [new Relationship("rId5", Rel + "image", "media/a.svg"), new Relationship("rId6", Rel + "styles", "styles.xml")],
            p =>
            {
                p.AddPart("/word/media/a.svg", "image/svg+xml", Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\"><script>alert(1)</script></svg>"));
                p.AddPart("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", Encoding.UTF8.GetBytes(
                    "<w:styles xmlns:w=\"" + TestDocs.WNs + "\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"" + font + "\"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"));
            });
        string html = d.ToHtml();
        LinkChecks.Safe(html);
        Assert.DoesNotContain("data:image/svg", html, StringComparison.Ordinal);
        Assert.Equal(1, d.ExportLoss!.CountOf("loss.html-images"));

        using Document png = Document.FromHtml("<p><img src=\"data:image/png;base64," + Png + "\"></p>");
        Assert.Contains("<img src=\"data:image/png;base64,", png.ToHtml(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("html")]
    [InlineData("markdown")]
    public void Template_markup_and_link_values(string kind)
    {
        foreach (string url in All.Where(u => XmlText(u) && u.IndexOfAny(['\n', '\r']) < 0))
        {
            string value = kind == "html"
                ? "<p><a href=\"" + Attr(url) + "\">label</a></p>"
                : "[label](<" + url.Replace("\\", "\\\\").Replace("<", "\\<").Replace(">", "\\>") + ">)";
            using Document d = TestDocs.Open("<w:p><w:r><w:t>{% " + kind + " v %}</w:t></w:r></w:p><w:p><w:r><w:t>{{ link(u, \"w\") }}</w:t></w:r></w:p>");
            Template.Render(d, new Dictionary<string, object?> { ["v"] = value, ["u"] = url });
            Check(d, url);
        }
    }
}
