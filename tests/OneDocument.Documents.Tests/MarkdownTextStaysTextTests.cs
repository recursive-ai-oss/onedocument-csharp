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

    private static string Markdown(string body, string? url = null, string? footnote = null)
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

        p.SetRelationships("/word/document.xml", rels);
        using Document d = Document.FromPackage(p);
        return d.ToMarkdown().TrimEnd('\n');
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
