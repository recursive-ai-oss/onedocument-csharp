using System.Text;

namespace RecursiveAI.OneDocument.Documents.Tests;

public class ExportTableColumnsTests
{
    private static string Row(string trPr, params (string Text, string TcPr)[] cells) =>
        "<w:tr><w:trPr>" + trPr + "</w:trPr>" + string.Concat(cells.Select(c => "<w:tc><w:tcPr>" + c.TcPr + "</w:tcPr><w:p><w:r><w:t>" + c.Text + "</w:t></w:r></w:p></w:tc>")) + "</w:tr>";

    private static string Table(string row) => "<w:tbl><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid>" + row + "</w:tbl>";

    private static (string Text, int Covered, long Lost) Export(string body, OfficeFormat format)
    {
        using Document d = TestDocs.Open(body);
        var file = new MemoryStream();
        d.SaveAs(file, format);
        string text;
        if (format == OfficeFormat.Odt)
        {
            using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(file.ToArray()));
            using var reader = new StreamReader(zip.GetEntry("content.xml")!.Open(), Encoding.UTF8);
            text = reader.ReadToEnd();
        }
        else
        {
            text = Encoding.Latin1.GetString(file.ToArray());
        }

        string mark = format == OfficeFormat.Odt ? "<table:covered-table-cell" : "\\clmrg";
        string code = format == OfficeFormat.Odt ? "loss.table-columns" : "loss.rtf-table-columns";
        return (text, text.Split(mark).Length - 1, d.ExportLoss!.CountOf(code));
    }

    [Theory]
    [InlineData(OfficeFormat.Odt, "gridSpan", "10000000")]
    [InlineData(OfficeFormat.Odt, "gridSpan", "2000000000")]
    [InlineData(OfficeFormat.Odt, "gridBefore", "2000000000")]
    [InlineData(OfficeFormat.Rtf, "gridSpan", "10000000")]
    [InlineData(OfficeFormat.Rtf, "gridSpan", "2000000000")]
    [InlineData(OfficeFormat.Rtf, "gridBefore", "2000000000")]
    public void A_huge_column_count_is_cut_and_the_cells_keep_their_text(OfficeFormat format, string element, string value)
    {
        string claim = "<w:" + element + " w:val=\"" + value + "\"/>";
        bool span = element == "gridSpan";
        string row = Row(span ? string.Empty : claim, ("first", span ? claim : string.Empty), ("second", span ? claim : string.Empty));

        (string text, int covered, long lost) = Export(Table(row), format);

        Assert.Contains("first", text, StringComparison.Ordinal);
        Assert.Contains("second", text, StringComparison.Ordinal);
        Assert.InRange(covered, 0, TableColumns.Max);
        Assert.InRange(text.Length, 1, 500_000);
        Assert.Equal(1, lost);
    }

    [Theory]
    [InlineData(OfficeFormat.Odt, "gridBefore")]
    [InlineData(OfficeFormat.Odt, "gridSpan")]
    [InlineData(OfficeFormat.Rtf, "gridSpan")]
    [InlineData(OfficeFormat.Rtf, "gridBefore")]
    public void Many_wide_rows_stop_adding_columns_at_the_budget(OfficeFormat format, string element)
    {
        string claim = "<w:" + element + " w:val=\"1000\"/>";
        bool span = element == "gridSpan";
        string rows = string.Concat(Enumerable.Range(0, 3000).Select(i => Row(span ? string.Empty : claim, ("c" + i + ";", span ? claim : string.Empty))));

        (string text, int covered, long lost) = Export(Table(rows), format);

        Assert.Contains("c0;", text, StringComparison.Ordinal);
        Assert.Contains("c2999;", text, StringComparison.Ordinal);
        Assert.InRange(covered, 0, TableColumns.Budget);
        Assert.True(lost > 0);
    }

    [Theory]
    [InlineData(OfficeFormat.Odt)]
    [InlineData(OfficeFormat.Rtf)]
    public void A_wide_table_within_the_limit_is_written_whole(OfficeFormat format)
    {
        string row = Row("<w:gridBefore w:val=\"2\"/><w:gridAfter w:val=\"2000000000\"/>", ("wide", "<w:gridSpan w:val=\"200\"/>"), ("next", string.Empty));

        (string text, int covered, long lost) = Export(Table(row), format);

        Assert.Contains("wide", text, StringComparison.Ordinal);
        Assert.Contains("next", text, StringComparison.Ordinal);
        // OpenDocument also covers the two columns before the first cell.
        Assert.Equal(format == OfficeFormat.Odt ? 201 : 199, covered);
        Assert.Equal(0, lost);
    }
}
