using System.Text;
using RecursiveAI.OneDocument.TestSupport;

namespace RecursiveAI.OneDocument.Documents.Tests;

// One paragraph can hold any number of runs and field characters: reading it must not search it once for each of them.
public class LargeParagraphTests
{
    private const string Begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> IF </w:instrText></w:r>";
    private const string End = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string Repeat(string text, int count) => new StringBuilder().Insert(0, text, count).ToString();

    private static void Walk(string body)
    {
        using Document document = TestDocs.Open("<w:p>" + body + "</w:p>");
        _ = document.Fields().Count;
        foreach (Paragraph paragraph in document.Body.Paragraphs())
        {
            _ = paragraph.ResolvedProperties.StyleId;
            foreach (Run run in paragraph.Runs())
            {
                _ = run.ResolvedProperties.Bold;
                _ = run.StyleId;
            }
        }
    }

    [Theory]
    [InlineData("<w:r><w:t>x </w:t></w:r>", "")]
    [InlineData(Begin, "")]
    [InlineData(End, "")]
    [InlineData(Begin, End)]
    public void Reading_every_run_grows_with_the_number_of_runs(string open, string close) =>
        Growth.AssertLinear(3000, count =>
        {
            string body = Repeat(open, count) + Repeat(close, count);
            return () => Walk(body);
        });

    [Fact]
    public void Properties_found_in_a_long_paragraph_follow_edits()
    {
        using Document document = TestDocs.Open("<w:p>" + Repeat("<w:r><w:t>x</w:t></w:r>", 100) + "</w:p>");
        Paragraph paragraph = document.Body.Paragraphs().First();
        Assert.Null(paragraph.StyleId);
        paragraph.StyleId = "Title";
        Assert.Equal("Title", paragraph.StyleId);
        paragraph.Properties!.Value.Markup.Node.Remove();
        Assert.Null(paragraph.StyleId);
    }
}
