using System.Text.RegularExpressions;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// Exports whose work followed the area of a sheet rather than what the sheet holds.
public class SparseExportTests
{
    [Fact]
    public void Html_keeps_merged_ranges_without_listing_the_cells_they_cover()
    {
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        // Six thousand whole rows: ninety-eight million covered cells.
        for (int r = 1; r <= 6000; r++)
        {
            s["A" + r].SetNumber(r);
            s.Merge(CellRange.Parse("A" + r + ":XFD" + r));
        }

        string html = wb.ToHtml();

        Assert.Equal(6000, Regex.Count(html, "<td colspan=\"16384\""));
        Assert.DoesNotContain("<td></td>", html, StringComparison.Ordinal);
    }

    [Fact]
    public void Html_leaves_out_exactly_the_covered_cells()
    {
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        s["A1"].SetString("tall");
        s["C2"].SetString("after");
        s["E3"].SetString("end");
        // One range reaches past the cells in use.
        s.Merge(CellRange.Parse("A1:B3"));
        s.Merge(CellRange.Parse("D2:H2"));

        string html = wb.ToHtml(new HtmlExportOptions { Fragment = true });

        Assert.Contains("<tr><td colspan=\"2\" rowspan=\"3\">tall</td></tr>", html, StringComparison.Ordinal);
        Assert.Contains("<tr><td>after</td></tr>", html, StringComparison.Ordinal);
        Assert.Contains("<tr><td></td><td></td><td>end</td></tr>", html, StringComparison.Ordinal);
    }
}
