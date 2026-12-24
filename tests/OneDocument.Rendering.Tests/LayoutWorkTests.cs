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
        Assert.InRange(layout.Pages.Count, pages - 1, pages + 1);
        return allocated;
    }
}
