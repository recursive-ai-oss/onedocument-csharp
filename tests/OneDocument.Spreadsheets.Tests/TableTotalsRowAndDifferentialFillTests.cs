using System.IO.Compression;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// Two things Excel reads differently from what the attributes suggest: a table with a totals row, and the fill of a differential format.
public class TableTotalsRowAndDifferentialFillTests
{
    private static byte[] Save(Workbook wb, OfficeFormat format = OfficeFormat.Xlsx)
    {
        using var made = new MemoryStream();
        wb.SaveAs(made, format);
        return made.ToArray();
    }

    private static Workbook Open(byte[] file) => Workbook.Open(new MemoryStream(file));

    private static string Part(byte[] file, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(zip.GetEntry(name)!.Open());
        return reader.ReadToEnd();
    }

    private static Workbook TableBook()
    {
        Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws["A1"].SetString("Item");
        ws["A2"].SetString("nut");
        ws.Tables.Add("Stock", CellRange.Parse("A1:A2"));
        return wb;
    }

    private static void AddTotals(Table table)
    {
        table.Markup.Root.SetAttribute("ref", "A1:A3");
        table.Markup.Root.SetAttribute("totalsRowCount", "1");
    }

    [Fact]
    public void A_table_with_a_totals_row_does_not_say_one_was_never_shown()
    {
        using Workbook wb = TableBook();
        Assert.Contains("totalsRowShown=\"0\"", Part(Save(wb), "xl/tables/table1.xml"));
        AddTotals(wb.Sheets[0].Tables["Stock"]!);
        byte[] file = Save(wb);
        Assert.DoesNotContain("totalsRowShown", Part(file, "xl/tables/table1.xml"));

        // Taken away again, the attribute stays away: the row has been shown.
        using Workbook again = Open(file);
        Table table = again.Sheets[0].Tables["Stock"]!;
        table.Markup.Root.RemoveAttribute("totalsRowCount");
        table.Markup.Root.SetAttribute("ref", "A1:A2");
        byte[] removed = Save(again);
        Assert.DoesNotContain("totalsRow", Part(removed, "xl/tables/table1.xml"));

        using Workbook binary = Open(Save(Open(file), OfficeFormat.Xlsb));
        Assert.Equal(1, binary.Sheets[0].Tables["Stock"]!.TotalsRowCount);
        Assert.DoesNotContain("totalsRowShown", Part(Save(binary), "xl/tables/table1.xml"));
    }

    [Fact]
    public void A_table_never_given_totals_keeps_saying_so_through_the_binary_format()
    {
        using Workbook wb = TableBook();
        using Workbook binary = Open(Save(wb, OfficeFormat.Xlsb));
        Assert.Contains("totalsRowShown=\"0\"", Part(Save(binary), "xl/tables/table1.xml"));
    }

    [Fact]
    public void A_stored_table_with_the_pair_is_corrected_when_the_table_is_changed()
    {
        using Workbook wb = TableBook();
        var made = new MemoryStream();
        made.Write(Save(wb));
        using (var zip = new ZipArchive(made, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string name = "xl/tables/table1.xml";
            string xml;
            using (var reader = new StreamReader(zip.GetEntry(name)!.Open()))
            {
                xml = reader.ReadToEnd();
            }

            zip.GetEntry(name)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(xml.Replace(" totalsRowShown=\"0\"", " totalsRowCount=\"1\" totalsRowShown=\"0\"", StringComparison.Ordinal).Replace("<table ", "<table  ", StringComparison.Ordinal));
        }

        using Workbook untouched = Open(made.ToArray());
        _ = untouched.Sheets[0].Tables["Stock"]!.Range;
        untouched.Sheets[0]["C1"].Value = 1;
        Assert.Contains("totalsRowShown=\"0\"", Part(Save(untouched), "xl/tables/table1.xml"));

        using Workbook changed = Open(made.ToArray());
        changed.Sheets[0].Tables["Stock"]!.Resize(CellRange.Parse("A1:A3"));
        Assert.DoesNotContain("totalsRowShown", Part(Save(changed), "xl/tables/table1.xml"));
    }

    private static Workbook RuleBook(CellFill fill)
    {
        Workbook wb = Workbook.Create();
        wb.Sheets[0].ConditionalFormats.Add(CellRange.Parse("A1:A3"), ConditionalRuleSpec.Expression("A1>0", wb.Styles.AddDifferentialFormat(new DifferentialFormat(Fill: fill))));
        return wb;
    }

    [Fact]
    public void A_solid_differential_fill_is_written_as_the_background_and_reads_the_same_from_every_format()
    {
        StyleColor colour = StyleColor.FromRgb(0xFFC7CE);
        using Workbook wb = RuleBook(CellFill.Solid(colour));
        Assert.Contains("<dxf><fill><patternFill><bgColor rgb=\"FFFFC7CE\"/></patternFill></fill></dxf>", Part(Save(wb), "xl/styles.xml"));
        foreach (OfficeFormat format in new[] { OfficeFormat.Xlsx, OfficeFormat.Xlsb })
        {
            using Workbook read = Open(Save(wb, format));
            Assert.Equal(new CellFill(FillPattern.Solid, colour, colour), read.Styles.GetDifferentialFormat(0).Fill);
        }

        // .xls gives the colour as a place in the workbook's palette.
        using Workbook legacy = Open(Save(wb, OfficeFormat.Xls));
        CellFill fill = legacy.Styles.GetDifferentialFormat(0).Fill!;
        Assert.Equal(FillPattern.Solid, fill.Pattern);
        Assert.Equal(fill.Foreground, fill.Background);
    }

    [Fact]
    public void The_old_form_with_the_colour_in_the_foreground_reads_as_the_same_colour()
    {
        using Workbook wb = RuleBook(CellFill.Solid(StyleColor.FromRgb(0xFFC7CE)));
        var made = new MemoryStream();
        made.Write(Save(wb));
        using (var zip = new ZipArchive(made, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string name = "xl/styles.xml";
            string xml;
            using (var reader = new StreamReader(zip.GetEntry(name)!.Open()))
            {
                xml = reader.ReadToEnd();
            }

            zip.GetEntry(name)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(xml.Replace("<patternFill><bgColor rgb=\"FFFFC7CE\"/>", "<patternFill patternType=\"solid\"><fgColor rgb=\"FFFFC7CE\"/><bgColor auto=\"1\"/>", StringComparison.Ordinal));
        }

        using Workbook old = Open(made.ToArray());
        StyleColor colour = StyleColor.FromRgb(0xFFC7CE);
        Assert.Equal(new CellFill(FillPattern.Solid, colour, colour), old.Styles.GetDifferentialFormat(0).Fill);
    }

    [Fact]
    public void A_cell_fill_keeps_its_colour_in_the_foreground()
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["A1"].Value = 1;
        wb.Sheets[0]["A1"].SetStyle(new CellStyleSpec { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFC7CE)) });
        Assert.Contains("<fgColor rgb=\"FFFFC7CE\"/>", Part(Save(wb), "xl/styles.xml"));
    }

    [Fact]
    public void Superscript_in_a_differential_font_survives_xls()
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0].ConditionalFormats.Add(CellRange.Parse("A1:A3"), ConditionalRuleSpec.Expression("A1>0",
            wb.Styles.AddDifferentialFormat(new DifferentialFormat(new CellFont(VerticalAlignment: FontVerticalAlignment.Superscript)))));
        using Workbook read = Open(Save(wb, OfficeFormat.Xls));
        Assert.Equal(FontVerticalAlignment.Superscript, read.Styles.GetDifferentialFormat(0).Font!.VerticalAlignment);
    }
}
