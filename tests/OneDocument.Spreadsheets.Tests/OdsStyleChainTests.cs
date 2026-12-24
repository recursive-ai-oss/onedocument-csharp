using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.TestSupport;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

public class OdsStyleChainTests
{
    static OdsStyleChainTests() => SpreadsheetFormats.Register(FormatRegistry.Default);

    private const string Ns =
        "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
        "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" " +
        "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\"";

    // Every cell has a style of its own, whose parent is the one before; only the first sets a fill.
    private static byte[] Chain(int count)
    {
        var styles = new StringBuilder();
        var rows = new StringBuilder();
        for (int i = 0; i < count; i++)
        {
            styles.Append("<style:style style:name=\"s" + i + "\" style:family=\"table-cell\"" + (i == 0 ? "" : " style:parent-style-name=\"s" + (i - 1) + "\"") + ">")
                .Append(i == 0 ? "<style:table-cell-properties fo:background-color=\"#ff0000\"/>" : "").Append("</style:style>");
            rows.Append("<table:table-row><table:table-cell table:style-name=\"s" + i + "\" office:value-type=\"string\"><text:p>a</text:p></table:table-cell></table:table-row>");
        }

        return Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document " + Ns + " office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.spreadsheet\">" +
            "<office:styles>" + styles + "</office:styles><office:body><office:spreadsheet><table:table table:name=\"t\">" + rows + "</table:table></office:spreadsheet></office:body></office:document>");
    }

    private static string Styles(byte[] ods)
    {
        using var saved = new MemoryStream();
        using Workbook workbook = Workbook.Open(new MemoryStream(ods));
        workbook.SaveAs(saved, OfficeFormat.Xlsx);
        saved.Position = 0;
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read);
        using var reader = new StreamReader(zip.GetEntry("xl/styles.xml")!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    [Fact]
    public void A_long_chain_of_parent_styles_is_read_in_proportion_to_its_length()
    {
        Assert.Contains("FFFF0000", Styles(Chain(50)), StringComparison.Ordinal);
        Growth.AssertLinear(250, count =>
        {
            byte[] ods = Chain(count);
            return () => Styles(ods);
        });
    }
}
