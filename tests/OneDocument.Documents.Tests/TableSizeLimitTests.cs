using System.Text;

namespace RecursiveAI.OneDocument.Documents.Tests;

// A table is as wide as its widest row, so a few kilobytes of spans can name billions of grid cells. That is refused.
public sealed class TableSizeLimitTests
{
    [Fact]
    public void AGridTooLargeToBuildIsRefused()
    {
        using Document doc = WideRow(cells: 10, span: 16384, shortRows: 1000);
        Table table = doc.Body.Blocks().OfType<Table>().Single();
        OfficeLimitException e = Assert.Throws<OfficeLimitException>(() => table.Logical());
        Assert.Equal(nameof(OfficeLimits.MaxAllocationBytes), e.LimitName);
    }

    [Fact]
    public void AMarkdownTableTooLargeToWriteIsRefused()
    {
        using Document doc = WideRow(cells: 600, span: 64, shortRows: 1000);
        OfficeLimitException e = Assert.Throws<OfficeLimitException>(() => doc.SaveAs(new MemoryStream(), OfficeFormat.Markdown));
        Assert.Equal(nameof(OfficeLimits.MaxAllocationBytes), e.LimitName);
    }

    private static Document WideRow(int cells, int span, int shortRows)
    {
        var table = new StringBuilder("<w:tbl><w:tr>");
        table.Insert(table.Length, $"<w:tc><w:tcPr><w:gridSpan w:val=\"{span}\"/></w:tcPr><w:p/></w:tc>", cells).Append("</w:tr>");
        table.Insert(table.Length, "<w:tr><w:tc><w:p/></w:tc></w:tr>", shortRows).Append("</w:tbl>");
        return TestDocs.Open(table.ToString());
    }
}
