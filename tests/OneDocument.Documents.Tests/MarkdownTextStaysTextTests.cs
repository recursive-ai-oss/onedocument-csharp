using System.Text;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Documents.Tests;

/// <summary>
/// What the Markdown writer puts out must read as the document's text to other readers too, not only to ours. The expected strings were checked
/// with cmark-gfm and markdown-it, with and without footnotes.
/// </summary>
public class MarkdownTextStaysTextTests
{
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

    private static string Xml(string v) => v.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    private static string Run(string text) => "<w:r><w:t xml:space=\"preserve\">" + Xml(text) + "</w:t></w:r>";

    private static string Code(string text) =>
        "<w:r><w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/></w:rPr><w:t xml:space=\"preserve\">" + Xml(text) + "</w:t></w:r>";

    private static string P(params string[] runs) => "<w:p>" + string.Concat(runs) + "</w:p>";

    private static string Cell(string content) => "<w:tbl><w:tr><w:tc>" + P(Run("h")) + "</w:tc></w:tr><w:tr><w:tc>" + content + "</w:tc></w:tr></w:tbl>";

    private static string Link(string text) => "<w:hyperlink r:id=\"rId7\">" + Run(text) + "</w:hyperlink>";

    private static string Markdown(string body, string? url = null, string? footnote = null, bool picture = false)
    {
        var p = OpcPackage.Create(OfficeLimits.Default);
        p.SetRelationships(null, [new Relationship("rId1", Rel + "officeDocument", "word/document.xml")]);
        p.AddPart("/word/document.xml", Wml + "document.main+xml", Encoding.UTF8.GetBytes(
            "<w:document xmlns:w=\"" + TestDocs.WNs + "\" xmlns:r=\"" + TestDocs.RNs + "\"><w:body>" + body + "</w:body></w:document>"));
        var rels = new List<Relationship>();
        if (url is not null)
        {
            rels.Add(new Relationship("rId7", Rel + "hyperlink", url, RelationshipTargetMode.External));
        }

        if (footnote is not null)
        {
            p.AddPart("/word/footnotes.xml", Wml + "footnotes+xml", Encoding.UTF8.GetBytes(
                "<w:footnotes xmlns:w=\"" + TestDocs.WNs + "\"><w:footnote w:id=\"1\">" + footnote + "</w:footnote></w:footnotes>"));
            rels.Add(new Relationship("rId8", Rel + "footnotes", "footnotes.xml"));
        }

        if (picture)
        {
            p.AddPart("/word/media/i.png", "image/png", new byte[] { 1 });
            rels.Add(new Relationship("rId9", Rel + "image", "media/i.png"));
        }

        p.SetRelationships("/word/document.xml", rels);
        using Document d = Document.FromPackage(p);
        return d.ToMarkdown().TrimEnd('\n');
    }

    private static string Picture(string alternative) =>
        "<w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:docPr id=\"1\" name=\"p\" descr=\"" + Xml(alternative) +
        "\"/><a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" r:embed=\"rId9\"/></wp:inline></w:drawing></w:r>";

    // A paragraph in a code style, one line for each argument.
    private static string Block(params string[] lines) =>
        "<w:p><w:pPr><w:pStyle w:val=\"SourceCode\"/></w:pPr>" + string.Join("<w:r><w:br/></w:r>", lines.Select(Run)) + "</w:p>";

    private const string Markup = "<img src=x onerror=alert(1)>";

    [Theory]
    [InlineData("$$", @"\$\$", "$$")]
    [InlineData("$$ x", @"\$\$ x", "a $$")]
    [InlineData("$$$", @"\$\$\$", "$$ (1)")]
    [InlineData("$$ x $$ y", @"\$\$ x \$\$ y", "$$")]
    public void Two_dollars_that_start_a_line_do_not_take_a_later_fence_into_a_formula(string text, string written, string codeLine)
    {
        string block = "```\n" + codeLine + "\n" + Markup + "\n```";
        Assert.Equal(written + "\n\n" + block, Markdown(P(Run(text)) + Block(codeLine, Markup)));
        Assert.Equal("[^1]\n\n[^1]: " + written + "\n\n    " + block.Replace("\n", "\n    "), Markdown(P(Note), footnote: P(Run(text)) + Block(codeLine, Markup)));
        Assert.Equal("[^1]\n\n" + block + "\n\n[^1]: n", Markdown(P(Note) + Block(codeLine, Markup), footnote: P(Run("n"))));
    }

    [Theory]
    [InlineData("$x^2$ here", @"\$x^2\$ here")]
    [InlineData("$$a+b$$", @"\$\$a+b\$\$")]
    [InlineData("pay $5 or $10", @"pay \$5 or \$10")]
    [InlineData("$`x`$ here", @"\$\`x\`\$ here")]
    [InlineData(@"\$x$ here", @"\\\$x\$ here")]
    [InlineData(@"\(x^2\) here", @"\\(x^2\\) here")]
    [InlineData(@"\[x^2\]", @"\\\[x^2\\\]")]
    [InlineData("see [x^2] here", @"see \[x^2\] here")]
    [InlineData("[x^2]", @"&#91;x^2\]")]
    [InlineData("[1] and [2]", @"&#91;1\] and \[2\]")]
    [InlineData("[1] Smith", @"&#91;1\] Smith")]
    [InlineData("see [1]", @"see \[1\]")]
    [InlineData("[draft", @"\[draft")]
    [InlineData("only $5", "only $5")]
    public void Text_does_not_become_a_formula(string text, string written)
    {
        Assert.Equal(written, Markdown(P(Run(text))));
        using Document back = Document.ParseMarkdown(written);
        Assert.Equal(text, back.ExtractText().TrimEnd());
    }

    [Fact]
    public void A_bracket_that_starts_a_block_is_not_closed_by_a_later_one()
    {
        Assert.Equal("&#91;a\n\nb\\]", Markdown(P(Run("[a")) + P(Run("b]"))));
        Assert.Equal("&#91;a\n\n```\n\\]\n```", Markdown(P(Run("[a")) + Block(@"\]")));
        Assert.Equal("```\n\\[x\\]\n```", Markdown(Block(@"\[x\]")));
    }

    [Fact]
    public void Dollars_in_a_cell_or_a_footnote_do_not_become_a_formula()
    {
        Assert.EndsWith(@"| \$x\$ |", Markdown(Cell(P(Run("$x$")))), StringComparison.Ordinal);
        Assert.Equal("[^1]\n\n[^1]: \\$x\\$", Markdown(P(Note), footnote: P(Run("$x$"))));
    }

    [Fact]
    public void A_parenthesis_after_a_footnote_reference_does_not_open_a_formula() =>
        Assert.StartsWith("[^1]&#40;see [w](", Markdown(P(Note, Run("(see "), Link("w")), "a(1)", footnote: P(Run("n."))), StringComparison.Ordinal);

    [Fact]
    public void Dollars_in_front_matter_do_not_become_a_formula()
    {
        var p = OpcPackage.Create(OfficeLimits.Default);
        p.SetRelationships(null, [new Relationship("rId1", Rel + "officeDocument", "word/document.xml"),
            new Relationship("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml")]);
        p.AddPart("/word/document.xml", Wml + "document.main+xml", Encoding.UTF8.GetBytes("<w:document xmlns:w=\"" + TestDocs.WNs + "\"><w:body/></w:document>"));
        p.AddPart("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml", Encoding.UTF8.GetBytes(
            "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>a $x$</dc:title><dc:subject>\\(y\\)</dc:subject></cp:coreProperties>"));
        using Document d = Document.FromPackage(p);
        string markdown = d.ToMarkdown();
        Assert.Contains(@"title: ""a \x24x\x24""", markdown, StringComparison.Ordinal);
        Assert.Contains(@"subject: ""\\(y\\)""", markdown, StringComparison.Ordinal);
        using Document back = Document.ParseMarkdown(markdown);
        Assert.Equal("a $x$", back.Properties.Core.Title);
        Assert.Equal(@"\(y\)", back.Properties.Core.Subject);
    }

    [Fact]
    public void A_dollar_in_alternative_text_does_not_give_the_picture_the_address_of_a_later_link()
    {
        const string Url = "https://a.example/t";
        Assert.Equal(@"![a \$](media/image1.png)[x \$](" + Url + ")", Markdown(P(Picture("a $"), Link("x $")), Url, picture: true));
        Assert.Equal(@"![a \$](media/image1.png) and \$5", Markdown(P(Picture("a $"), Run(" and $5")), picture: true));
    }

    [Theory]
    [InlineData("http://a.example/$[x](javascript:alert(1))", @"\$ <http://a.example/$[x](javascript:alert(1))>")]
    [InlineData("http://a.example/ $[x](javascript:alert(1))", @"\$ [a](<http://a.example/ $[x](javascript:alert(1))>)")]
    public void A_dollar_in_text_does_not_pair_with_one_in_an_address(string url, string expected)
    {
        string label = url.Contains(' ') ? "a" : url;
        Assert.Equal(expected, Markdown(P(Run("$ "), Link(label)), url));
    }

    [Fact]
    public void A_dollar_in_text_does_not_pair_with_one_in_a_link_label()
    {
        const string Url = "http://a.example/ [x](javascript:alert(1))";
        Assert.Equal(@"\$ [\$](<" + Url + ">)", Markdown(P(Run("$ "), Link("$")), Url));
        Assert.Equal(@"\$\$1 [\$](<" + Url + ">)" + "\n\n```\n$$\n```", Markdown(P(Run("$$1 "), Link("$")) + Block("$$"), Url));
    }

    private const string Note = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>";

    [Theory]
    [InlineData("javascript&colon;alert(1)", @"[a](javascript&amp;colon;alert\(1\))")]
    [InlineData("javascript&#58;alert(1)", @"[a](javascript&amp;#58;alert\(1\))")]
    [InlineData("https://a.example/?x=1&y=2", "[a](https://a.example/?x=1&y=2)")]
    public void A_character_reference_in_an_address_stays_text(string url, string expected)
    {
        Assert.Equal(expected, Markdown(P(Link("a")), url));
        Assert.EndsWith("| " + expected + " |", Markdown(Cell(P(Link("a"))), url), StringComparison.Ordinal);
        Assert.Equal("[a](#javascript&amp;colon;x)", Markdown(P("<w:hyperlink r:id=\"rId7\" w:anchor=\"javascript&amp;colon;x\">" + Run("a") + "</w:hyperlink>"), ""));
    }

    // Each address once as a hyperlink's target and once in a HYPERLINK field.
    [Theory]
    [InlineData("javascript:alert(1)", "click")]
    [InlineData("JaVaScRiPt:alert(1)", "click")]
    [InlineData("  javascript:alert(1)", "click")]
    [InlineData("java\tscript:alert(1)", "click")]
    [InlineData("java\nscr\ript:alert(1)", "click")]
    [InlineData("java script:alert(1)", "click")]
    [InlineData("vbscript:msgbox(1)", "click")]
    [InlineData("data:text/html;base64,PHNjcmlwdD5hbGVydCgxKTwvc2NyaXB0Pg==", "click")]
    [InlineData("javascript&colon;alert(1)", @"[click](javascript&amp;colon;alert\(1\))")]
    [InlineData("javascript&#58;alert(1)", @"[click](javascript&amp;#58;alert\(1\))")]
    [InlineData("javascript&#x3A;alert(1)", @"[click](javascript&amp;#x3A;alert\(1\))")]
    [InlineData("java&#9;script:alert(1)", @"[click](java&amp;#9;script:alert\(1\))")]
    public void A_script_address_is_no_link_from_a_hyperlink_or_a_field(string url, string expected)
    {
        Assert.Equal(expected, Markdown(P(Link("click")), url));
        string instruction = Xml("HYPERLINK \"" + url + "\"").Replace("\t", "&#9;").Replace("\n", "&#10;").Replace("\r", "&#13;");
        Assert.Equal(expected, Markdown(P("<w:fldSimple w:instr=\"" + instruction + "\">" + Run("click") + "</w:fldSimple>")));
        Assert.Equal(expected, Markdown(P(
            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">" + instruction + "</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            Run("click") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")));
    }

    [Theory]
    [InlineData("<w:hyperlink r:id=\"rId7\"/>")]
    [InlineData("<w:hyperlink r:id=\"rId7\"><w:r><w:t xml:space=\"preserve\"> </w:t></w:r></w:hyperlink>")]
    [InlineData("<w:fldSimple w:instr=\"HYPERLINK page.html\"/>")]
    [InlineData("<w:r><w:t></w:t></w:r>")]
    public void Code_stretches_around_something_that_prints_nothing_are_one_code_span(string nothing) =>
        Assert.Equal("``a`<img src=x onerror=alert(1)>``", Markdown(P(Code("a"), nothing, Code("`"), nothing, Code("<img src=x onerror=alert(1)>")), "page.html"));

    [Theory]
    [InlineData("javascript:alert(1)", "[^1]:\n\n    javascript:alert(1)")]
    [InlineData("javascript&colon;alert(1)", "[^1]:\n\n    javascript\\&colon;alert(1)")]
    [InlineData("See.", "[^1]: See.")]
    [InlineData("https://a.example/", "[^1]: https://a.example/")]
    [InlineData("javascript: is a scheme", "[^1]: javascript: is a scheme")]
    public void A_footnote_does_not_define_a_link_to_another_kind_of_address(string note, string expected)
    {
        string md = Markdown(P(Run("A"), Note), footnote: P(Run(note)));
        Assert.Equal("A[^1]\n\n" + expected, md);
        using Document back = Document.ParseMarkdown(md);
        Assert.Contains(note, back.ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("\u2028javascript:alert(1)")]
    [InlineData("javascript:alert(1) \u2028")]
    [InlineData("\u3000javascript:alert(1)\u00a0")]
    public void A_footnote_with_other_spaces_around_an_unsafe_address_defines_no_link(string note) =>
        Assert.StartsWith("A[^1]\n\n[^1]:\n\n    ", Markdown(P(Run("A"), Note), footnote: P(Run(note))), StringComparison.Ordinal);

    [Fact]
    public void A_footnote_reference_stays_one()
    {
        Assert.StartsWith("[^1]\\(javascript:alert(1))", Markdown(P(Note, Run("(javascript:alert(1))")), footnote: P(Run("n."))), StringComparison.Ordinal);
        Assert.StartsWith("[^1]\\: javascript:alert(1)", Markdown(P(Note, Run(": javascript:alert(1)")), footnote: P(Run("n."))), StringComparison.Ordinal);
        Assert.StartsWith("a\\![^1]", Markdown(P(Run("a!"), Note), footnote: P(Run("n."))), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("!", @"\![a](page.html)")]
    [InlineData("^", @"\^[a](page.html)")]
    public void Text_before_a_link_does_not_change_what_the_link_is(string before, string expected) =>
        Assert.Equal(expected, Markdown(P(Run(before), Link("a")), "page.html"));

    [Theory]
    [InlineData("http://a.example/", "<img>", @"http\://a.example/\<img\>")]
    [InlineData("www.a.example", "[x](javascript:alert(1))", @"www\.a.example\[x\](javascript:alert(1))")]
    [InlineData("HTTPS://a.example/", "`", @"HTTPS\://a.example/\`")]
    [InlineData("see http://a.example/x_y", " <b>", @"see http://a.example/x_y \<b\>")]
    public void A_bare_address_cannot_take_the_next_escape_with_it(string first, string then, string expected) =>
        Assert.Equal(expected, Markdown(P(Run(first), Run(then))));

    [Fact]
    public void A_bare_address_cannot_open_a_code_span_it_runs_into() =>
        Assert.Equal("http\\://a.example/`<img>`", Markdown(P(Run("http://a.example/"), Code("<img>"))));

    [Theory]
    [InlineData("a|<img>", @"| `a\|<img>` |")]
    [InlineData(@"a\|<img>", @"| `a\`\|`<img>` |")]
    [InlineData(@"a\\|<img>", @"| `a\\`\|`<img>` |")]
    public void Code_in_a_table_cell_cannot_split_the_cell(string code, string row) =>
        Assert.EndsWith(row, Markdown(Cell(P(Code(code)))), StringComparison.Ordinal);
}
