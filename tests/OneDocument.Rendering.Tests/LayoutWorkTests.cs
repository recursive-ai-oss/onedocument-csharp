using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;

namespace RecursiveAI.OneDocument.Rendering.Tests;

// Each page must cost about the same however long the document is. Work is counted as bytes allocated on this thread, which does
// not depend on the machine: reading the body or the earlier sections again for every page or section allocates in proportion
// to the square of the length.
public sealed class LayoutWorkTests
{
    private static readonly FontLibrary Fonts = FontLibrary.CreateDefault();

    [Theory]
    [InlineData("breaks")]
    [InlineData("sections")]
    [InlineData("headers")]
    [InlineData("styleref-header")]
    [InlineData("styleref-header-none")]
    [InlineData("styleref-body")]
    [InlineData("lists")]
    public void TheWorkOfALayoutGrowsWithItsPagesAndNotWithTheirSquare(string shape)
    {
        Allocated(shape, 50); // loads what is loaded once
        double small = Allocated(shape, 250);
        double large = Allocated(shape, 2000);
        Assert.True(large < small * 8 * 1.3, $"8 times the pages took {large / small:0.0} times the work.");
    }

    private static long Allocated(string shape, int pages)
    {
        string Repeat(string s) => string.Concat(Enumerable.Repeat(s, pages - 1));
        const string Break = "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>";
        string Field(string instruction) => "<w:p>" + PageDocs.PageField(instruction, "x") + "</w:p>";
        const string Heading = "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Head</w:t></w:r></w:p>";
        byte[] Referring(string name) => PageDocs.Build(
            Heading + Repeat(Break),
            PageDocs.Sect(PageDocs.Ref("header", "default", "header1.xml")),
            [("header1.xml", PageDocs.Story("hdr", Field("STYLEREF \"" + name + "\"")))]);
        byte[] bytes = shape switch
        {
            "styleref-header" => Referring("heading 1"),
            "styleref-header-none" => Referring("no such style"),

            // A heading and a field that refers to it on every page, and one that finds nothing.
            "styleref-body" => PageDocs.Build(Repeat(Heading + Field("STYLEREF \"heading 1\"") + Field("STYLEREF missing") + Break), PageDocs.Sect(string.Empty)),

            // Every paragraph on a list of its own, each with an override.
            "lists" => TestDocx.Bytes(
                string.Concat(Enumerable.Range(1, pages * 2).Select(i => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{i}\"/></w:numPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>")) + Repeat(Break),
                numbering: "<w:numbering xmlns:w=\"" + TestDocx.W + "\">" +
                    string.Concat(Enumerable.Range(1, pages * 2).Select(i => $"<w:abstractNum w:abstractNumId=\"{i}\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>")) +
                    string.Concat(Enumerable.Range(1, pages * 2).Select(i => $"<w:num w:numId=\"{i}\"><w:abstractNumId w:val=\"{i}\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"3\"/></w:lvlOverride></w:num>")) +
                    "</w:numbering>"),

            "breaks" => PageDocs.Build(Repeat(Break), PageDocs.Sect(string.Empty)),
            "sections" => PageDocs.Build(Repeat(PageDocs.End(PageDocs.Sect(string.Empty))), PageDocs.Sect(string.Empty)),

            // A header stated once and inherited by every section, and a footer no section has.
            _ => PageDocs.Build(
                PageDocs.End(PageDocs.Sect(PageDocs.Ref("header", "default", "header1.xml"))) + Repeat(PageDocs.End(PageDocs.Sect(string.Empty))),
                PageDocs.Sect(string.Empty),
                [("header1.xml", PageDocs.Story("hdr", TestDocx.P("Head")))]),
        };
        using Document document = Document.Open(new MemoryStream(bytes));
        var options = new LayoutOptions { MaxPages = pages + 2, Fonts = Fonts };
        long before = GC.GetAllocatedBytesForCurrentThread();
        LayoutDocument layout = LayoutEngine.Layout(document, options, TestContext.Current.CancellationToken);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.InRange(layout.Pages.Count, pages - 1, shape == "lists" ? pages * 2 : pages + 1);
        return allocated;
    }

    // A header is on every page. What looks the same on each is formatted once; a page number is formatted for each.
    [Fact]
    public void TheParagraphsOfAHeaderThatLookTheSameOnEveryPageAreFormattedOnce()
    {
        const int Pages = 40;
        const int Paragraphs = 200;
        string header = "<w:p><w:r><w:t xml:space=\"preserve\">Page </w:t></w:r><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>" +
            string.Concat(Enumerable.Repeat(TestDocx.P("h"), Paragraphs));
        byte[] bytes = PageDocs.Build(
            string.Concat(Enumerable.Repeat("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>", Pages - 1)),
            PageDocs.Sect(PageDocs.Ref("header", "default", "header1.xml")),
            [("header1.xml", PageDocs.Story("hdr", header))]);
        using Document document = Document.Open(new MemoryStream(bytes));

        long before = LayoutEngine.StoryParagraphsFormatted;
        LayoutDocument layout = LayoutEngine.Layout(document, new LayoutOptions { Fonts = Fonts }, TestContext.Current.CancellationToken);
        long formatted = LayoutEngine.StoryParagraphsFormatted - before;

        int pages = layout.Pages.Count;
        Assert.InRange(pages, Pages - 1, Pages);
        Assert.InRange(formatted, Paragraphs + pages, 4 * (Paragraphs + pages)); // a layout takes a few passes at most
        for (int i = 0; i < pages; i++)
        {
            List<string> texts = [.. layout.Pages[i].Children.OfType<LayoutParagraph>().Where(p => p.Story == LayoutStory.Header).Select(p => p.Text)];
            Assert.Equal(Paragraphs + 1, texts.Count);
            Assert.Equal("Page " + (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), texts[0]);
        }
    }
}
