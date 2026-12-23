using System.Text;
using RecursiveAI.OneDocument.Documents.Markdown;
using RecursiveAI.OneDocument.Tests.Links;

namespace RecursiveAI.OneDocument.Documents.Tests;

/// <summary>The text of a paragraph stays its text, whatever its line breaks, bars and dollar signs would mean in Markdown.</summary>
public sealed class MarkdownBlockTests
{
    static MarkdownBlockTests() => DocumentFormats.Register(RecursiveAI.OneDocument.Formats.FormatRegistry.Default);

    private const string Tag = "<img src=x onerror=alert(1)>";

    private static string T(string s, bool code = false) =>
        "<w:r>" + (code ? "<w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/></w:rPr>" : string.Empty) +
        "<w:t xml:space=\"preserve\">" + s.Replace("&", "&amp;").Replace("<", "&lt;") + "</w:t></w:r>";

    private const string Br = "<w:r><w:br/></w:r>";

    private static string P(params string[] runs) => "<w:p>" + string.Concat(runs) + "</w:p>";

    private static string Html(string body, out string markdown)
    {
        using Document d = TestDocs.Open(body);
        markdown = d.ToMarkdown();
        return MdHtml.Render(MarkdownParser.Parse(markdown, MarkdownParserOptions.Gfm).Root, gfm: true);
    }

    [Theory]
    [InlineData("-|-")]
    [InlineData("|-|")]
    [InlineData("  -|-")]
    [InlineData(":-|-:")]
    [InlineData(":-")]
    [InlineData("- | -")]
    public void A_line_after_a_break_never_makes_a_table(string delimiter)
    {
        foreach (string body in new[]
        {
            P(T("|" + Tag, code: true), Br, T(delimiter)),
            P(T("a|b"), Br, T(delimiter)),
            P(T("a"), Br, T("b|c"), Br, T(delimiter)),
            "<w:p><w:pPr><w:pStyle w:val=\"Quote\"/></w:pPr>" + T("|" + Tag, code: true) + Br + T(delimiter) + "</w:p>",
        })
        {
            string html = Html(body, out string markdown);
            Assert.False(html.Contains("<table", StringComparison.Ordinal), markdown);
            LinkChecks.Safe(html);
        }
    }

    [Theory]
    [InlineData("  # not a heading", "# not a heading")]
    [InlineData(" - not a list", "- not a list")]
    [InlineData("  1. not a list", "1. not a list")]
    [InlineData("   ===", "===")]
    public void Spaces_before_a_block_marker_do_not_make_it_one(string line, string text)
    {
        foreach (string body in new[] { P(T(line)), P(T("above"), Br, T(line)) })
        {
            string html = Html(body, out string markdown);
            Assert.False(html.Contains("<h", StringComparison.Ordinal) || html.Contains("<ul", StringComparison.Ordinal) || html.Contains("<ol", StringComparison.Ordinal), markdown);
            Assert.Contains(text, html, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void A_bare_address_takes_neither_a_link_nor_a_dollar_escape_with_it()
    {
        string link = "<w:fldSimple w:instr=\"HYPERLINK &quot;http://a.example/'&gt;&lt;script&gt;alert(1)&lt;/script&gt;&quot;\">" + T("a b") + "</w:fldSimple>";
        LinkChecks.Safe(Html(P(T("http://a.example/x"), link), out string markdown));
        Assert.StartsWith("http\\://a.example/x[a b](", markdown, StringComparison.Ordinal);
        Html(P(T("http://a.example/x$"), T("$" + Tag, code: true)), out markdown);
        Assert.StartsWith("http\\://a.example/x\\$", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void A_dollar_beside_code_is_escaped_and_other_amounts_are_not()
    {
        Html(P(T("$"), T("$" + Tag, code: true)), out string markdown);
        Assert.Equal("\\$`$" + Tag + "`", markdown.Trim());
        Html(P(T("costs $5 and $6")), out markdown);
        Assert.Equal("costs \\$5 and \\$6", markdown.Trim());
        Html("<w:tbl><w:tr><w:tc>" + P(T("$")) + P(T("$x", code: true)) + "</w:tc></w:tr></w:tbl>", out markdown);
        Assert.Contains("\\$<br>`$x`", markdown, StringComparison.Ordinal);
    }
}
