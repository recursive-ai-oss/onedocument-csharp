using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;
using RecursiveAI.OneDocument.TestSupport;

namespace RecursiveAI.OneDocument.Rendering.Tests;

public sealed class LargeParagraphLayoutTests
{
    private static readonly FontLibrary Fonts = FontLibrary.CreateDefault();

    private static LayoutDocument Lay(string body)
    {
        using Document d = TestDocx.Open(body);
        return LayoutEngine.Layout(d, new LayoutOptions { Fonts = Fonts });
    }

    private static string Repeat(string text, int count) => new StringBuilder().Insert(0, text, count).ToString();

    [Theory]
    [InlineData("<w:r><w:t>x </w:t></w:r>")]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>")]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")]
    public void Layout_grows_with_the_number_of_runs(string run) =>
        Growth.AssertLinear(3000, count =>
        {
            string body = "<w:p>" + Repeat(run, count) + "</w:p>";
            return () => Lay(body);
        });

    [Fact]
    public void Layout_grows_with_the_number_of_bookmarks_left_open() =>
        Growth.AssertLinear(3000, count =>
        {
            var body = new StringBuilder("<w:p>");
            for (int i = 0; i < count; i++)
            {
                body.Append("<w:bookmarkStart w:id=\"").Append(i).Append("\" w:name=\"b").Append(i).Append("\"/><w:r><w:t>x </w:t></w:r>");
            }

            string xml = body.Append("</w:p>").ToString();
            return () => Lay(xml);
        });

    [Theory]
    [InlineData("word ")]
    [InlineData("w")]
    public void Layout_grows_with_the_length_of_the_text(string unit) =>
        Growth.AssertLinear(60_000 / unit.Length, count =>
        {
            string body = TestDocx.P(Repeat(unit, count));
            return () => Lay(body);
        });

    [Fact]
    public void Text_longer_than_one_shaping_piece_is_all_laid_out()
    {
        LayoutDocument layout = Lay(TestDocx.P(Repeat("word ", 10_000) + new string('w', 40_000) + "end"));
        string text = string.Concat(layout.Pages.SelectMany(p => p.BodyParagraphs).SelectMany(p => p.Lines).Select(l => l.Text));
        Assert.Equal(90_003, text.Length);
        Assert.EndsWith("wend", text);
    }

    [Fact]
    public void A_paragraph_past_the_allocation_limit_is_refused()
    {
        OfficeLimitException refused = Assert.Throws<OfficeLimitException>(() => Lay(TestDocx.P(new string('w', 5_000_000))));
        Assert.Equal(nameof(OfficeLimits.MaxAllocationBytes), refused.LimitName);
    }
}
