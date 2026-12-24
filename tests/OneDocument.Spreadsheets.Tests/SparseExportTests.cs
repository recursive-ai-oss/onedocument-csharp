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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Cells_far_apart_are_refused_once_the_empty_cells_between_them_pass_the_budget(bool markdown)
    {
        // A budget of 1,000 empty cells.
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        for (int i = 1; i <= 60; i++)
        {
            s[new CellAddress(i, i)].SetNumber(i);
        }

        var saved = new MemoryStream();
        wb.SaveAs(saved, OfficeFormat.Xlsx);
        using Workbook small = Workbook.Open(new MemoryStream(saved.ToArray()), new OpenContext(new OfficeLimits { MaxAllocationBytes = 64_000 }));

        var e = Assert.Throws<OfficeLimitException>(() => markdown ? small.ToMarkdown() : small.ToHtml());
        Assert.Equal(nameof(OfficeLimits.MaxAllocationBytes), e.LimitName);
        Assert.Equal(s.Name, e.Location.Container);
    }

    [Theory]
    [InlineData(1, false)]
    [InlineData(3, true)]
    public void Html_counts_the_empty_rows_of_every_sheet_against_the_budget(int sheets, bool refused)
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["A400"].SetNumber(1);
        for (int i = 1; i < sheets; i++)
        {
            wb.Sheets.Add("S" + i)["A400"].SetNumber(1);
        }

        var saved = new MemoryStream();
        wb.SaveAs(saved, OfficeFormat.Xlsx);
        // A budget of 1,000; each sheet has 399 empty rows.
        using Workbook small = Workbook.Open(new MemoryStream(saved.ToArray()), new OpenContext(new OfficeLimits { MaxAllocationBytes = 64_000 }));

        if (refused)
        {
            var e = Assert.Throws<OfficeLimitException>(() => small.ToHtml());
            Assert.Equal("S2", e.Location.Container);
        }
        else
        {
            Assert.Contains("<tr></tr>", small.ToHtml(), StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Cells_with_content_do_not_count_against_the_budget(bool markdown)
    {
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        for (int r = 1; r <= 100; r++)
        {
            for (int c = 1; c <= 20; c++)
            {
                s[new CellAddress(r, c)].SetNumber(c);
            }
        }

        var saved = new MemoryStream();
        wb.SaveAs(saved, OfficeFormat.Xlsx);
        using Workbook small = Workbook.Open(new MemoryStream(saved.ToArray()), new OpenContext(new OfficeLimits { MaxAllocationBytes = 64_000 }));

        Assert.NotEmpty(markdown ? small.ToMarkdown() : small.ToHtml());
    }
}
