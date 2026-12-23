using System.IO.Compression;
using RecursiveAI.OneDocument.Xlsb;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// The differential formats of conditional formatting in the binary workbook format, as Excel stores them.
public class XlsbDifferentialFormatTests
{
    private static byte[] Save(DifferentialFormat format)
    {
        using var made = new MemoryStream();
        using Workbook wb = Workbook.Create();
        wb.Sheets[0].ConditionalFormats.Add(CellRange.Parse("A1:A3"), ConditionalRuleSpec.Expression("A1>0", wb.Styles.AddDifferentialFormat(format)));
        wb.SaveAs(made, OfficeFormat.Xlsb);
        return made.ToArray();
    }

    private static List<byte[]> Records(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var bin = new MemoryStream();
        using (Stream entry = zip.GetEntry("xl/styles.bin")!.Open())
        {
            entry.CopyTo(bin);
        }

        var found = new List<byte[]>();
        var reader = new XlsbRecordReader(bin.ToArray(), new OpenContext(), "xl/styles.bin");
        while (reader.Read())
        {
            if (reader.Type == XlsbRecordType.DXF)
            {
                found.Add(reader.Data.ToArray());
            }
        }

        return found;
    }

    private static DifferentialFormat Reopen(byte[] file)
    {
        using Workbook wb = Workbook.Open(new MemoryStream(file));
        return wb.Styles.GetDifferentialFormat(0);
    }

    [Fact]
    public void A_solid_fill_is_written_as_the_background_colour_alone()
    {
        byte[] file = Save(new DifferentialFormat(Fill: CellFill.Solid(StyleColor.FromRgb(0xFF99CC))));

        // The record Excel 16.0.20625 writes for the same format.
        Assert.Equal("0080000001000200" + "0C00" + "05FF0000FF99CCFF", Convert.ToHexString(Assert.Single(Records(file))));
        StyleColor colour = StyleColor.FromRgb(0xFF99CC);
        Assert.Equal(new CellFill(FillPattern.Solid, colour, colour), Reopen(file).Fill);
    }

    [Fact]
    public void A_number_format_is_written_with_its_text()
    {
        byte[] file = Save(new DifferentialFormat(NumberFormatCode: "0.000\" kg\""));
        Assert.Equal("0.000\" kg\"", Reopen(file).NumberFormatCode);
    }

    [Fact]
    public void Font_and_border_read_back()
    {
        DifferentialFormat read = Reopen(Save(new DifferentialFormat(
            new CellFont(Bold: true, Italic: true, Underline: FontUnderline.Doubled, VerticalAlignment: FontVerticalAlignment.Superscript, Color: StyleColor.FromRgb(0x9C0006)),
            Border: new CellBorder { Left = new BorderSide(BorderLineStyle.Thin, StyleColor.FromRgb(0x0000FF)) })));
        Assert.True(read.Font!.Bold);
        Assert.True(read.Font.Italic);
        Assert.Equal(FontUnderline.Doubled, read.Font.Underline);
        Assert.Equal(FontVerticalAlignment.Superscript, read.Font.VerticalAlignment);
        Assert.Equal(StyleColor.FromRgb(0x9C0006), read.Font.Color);
        Assert.Equal(BorderLineStyle.Thin, read.Border!.Left.Style);
        Assert.Equal(StyleColor.FromRgb(0x0000FF), read.Border.Left.Color);
    }

    [Fact]
    public void A_patterned_fill_keeps_its_pattern_and_both_colours()
    {
        var fill = new CellFill(FillPattern.LightUp, StyleColor.FromRgb(0x0000FF), StyleColor.FromRgb(0xFFFF00));
        Assert.Equal(fill, Reopen(Save(new DifferentialFormat(Fill: fill))).Fill);
    }
}
