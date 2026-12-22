namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>A workbook's text is text in HTML and Markdown: neither writer makes links or pictures of it.</summary>
public sealed class LinkSchemeTests
{
    [Fact]
    public void Cell_text_and_link_formulas_stay_text()
    {
        using Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets[0];
        sheet["A1"].SetString("<a href=\"javascript:alert(1)\">x</a>");
        sheet["A2"].SetString("[y](javascript:alert(1)) <javascript:alert(1)>");
        sheet["A3"].Formula = "HYPERLINK(\"javascript:alert(1)\",\"z\")";
        book.Recalculate();
        string html = book.ToHtml();
        Assert.DoesNotContain("<a ", html, StringComparison.Ordinal);
        Assert.DoesNotContain("href", html.Replace("href=\"javascript:alert(1)\"&gt;", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal);
        sheet["A4"].SetString("http://a.example/<img>");
        string md = book.ToMarkdown();
        Assert.Contains("http\\://a.example/\\<img\\>", md, StringComparison.Ordinal);
        Assert.DoesNotContain("<a ", md.Replace("\\<a ", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal);
        Assert.DoesNotContain("[y]", md, StringComparison.Ordinal);
        Assert.DoesNotContain(" <javascript", md, StringComparison.Ordinal);
    }
}
