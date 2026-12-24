using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;

namespace RecursiveAI.OneDocument.Rendering.Tests;

// Each row of a long table must cost about the same however long the table is: finding a cell's place in it, and putting a part of
// it on a page, may not walk the rows again.
public sealed class TableWorkTests
{
    private static readonly FontLibrary Fonts = FontLibrary.CreateDefault();

    // A table style with regions for the first and last rows and columns, so every cell and paragraph asks where it stands.
    private static readonly string Styles = TestDocx.DefaultStyles.Replace(
        "</w:styles>",
        "<w:style w:type=\"table\" w:styleId=\"Banded\"><w:name w:val=\"Banded\"/><w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/></w:rPr></w:tblStylePr><w:tblStylePr w:type=\"lastRow\"><w:rPr><w:i/></w:rPr></w:tblStylePr><w:tblStylePr w:type=\"lastCol\"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>",
        StringComparison.Ordinal);

    [Theory]
    [InlineData("plain")]
    [InlineData("merged")]
    [InlineData("one-merge")]
    public void TheWorkOfATableGrowsWithItsRowsAndNotWithTheirSquare(string shape)
    {
        Measure(shape, 40); // loads what is loaded once
        (long smallBytes, long smallVisits) = Measure(shape, 400);
        (long largeBytes, long largeVisits) = Measure(shape, 3200);
        Assert.True(largeBytes < smallBytes * 8 * 1.3, $"8 times the rows took {(double)largeBytes / smallBytes:0.0} times the memory traffic.");
        Assert.True(largeVisits < smallVisits * 8 * 1.3, $"8 times the rows looked at {(double)largeVisits / smallVisits:0.0} times the cells.");
    }

    private static (long Bytes, long Visits) Measure(string shape, int rows)
    {
        var table = new StringBuilder("<w:tbl><w:tblPr><w:tblStyle w:val=\"Banded\"/><w:tblLook w:val=\"05E0\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>");
        for (int r = 0; r < rows; r++)
        {
            string merge = shape switch
            {
                "merged" => r % 3 == 0 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>",
                "one-merge" => r == 1 ? "<w:vMerge w:val=\"restart\"/>" : r > 1 ? "<w:vMerge/>" : string.Empty,
                _ => string.Empty,
            };
            table.Append("<w:tr>").Append(r == 0 ? "<w:trPr><w:tblHeader/></w:trPr>" : string.Empty)
                .Append("<w:tc><w:tcPr>").Append(merge).Append("</w:tcPr>").Append(TestDocx.P("a")).Append("</w:tc><w:tc>").Append(TestDocx.P("b")).Append("</w:tc></w:tr>");
        }

        table.Append("</w:tbl>").Append(TestDocx.P("after"));
        using Document document = Document.Open(new MemoryStream(TestDocx.Bytes(table.ToString(), styles: Styles)));
        var options = new LayoutOptions { Fonts = Fonts };
        long visits = FormattedTable.CellVisits;
        long bytes = GC.GetAllocatedBytesForCurrentThread();
        LayoutDocument layout = LayoutEngine.Layout(document, options, TestContext.Current.CancellationToken);
        bytes = GC.GetAllocatedBytesForCurrentThread() - bytes;
        visits = FormattedTable.CellVisits - visits;
        Assert.InRange(layout.Pages.Count, rows / 60, rows);
        Assert.True(visits > 0);
        return (bytes, visits);
    }
}
