using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.TestSupport;

namespace RecursiveAI.OneDocument.Presentations.Tests;

public class OdpStyleChainTests
{
    static OdpStyleChainTests() => PresentationFormats.Register(FormatRegistry.Default);

    private const string Ns =
        "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
        "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" " +
        "xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\"";

    // Every shape has a style of its own, whose parent is the one before; only the first sets a fill.
    private static byte[] Chain(int count)
    {
        var styles = new StringBuilder();
        var shapes = new StringBuilder();
        for (int i = 0; i < count; i++)
        {
            styles.Append("<style:style style:name=\"s" + i + "\" style:family=\"graphic\"" + (i == 0 ? "" : " style:parent-style-name=\"s" + (i - 1) + "\"") + ">")
                .Append(i == 0 ? "<style:graphic-properties draw:fill=\"solid\" draw:fill-color=\"#ff0000\"/>" : "").Append("</style:style>");
            shapes.Append("<draw:frame draw:style-name=\"s" + i + "\" svg:width=\"1cm\" svg:height=\"1cm\"><draw:text-box><text:p>a</text:p></draw:text-box></draw:frame>");
        }

        return Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document " + Ns + " office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.presentation\">" +
            "<office:styles>" + styles + "</office:styles><office:master-styles><style:master-page style:name=\"m\"/></office:master-styles>" +
            "<office:body><office:presentation><draw:page draw:master-page-name=\"m\">" + shapes + "</draw:page></office:presentation></office:body></office:document>");
    }

    private static string Slide(byte[] odp)
    {
        using var saved = new MemoryStream();
        using Presentation presentation = Presentation.Open(new MemoryStream(odp));
        presentation.SaveAs(saved, OfficeFormat.Pptx);
        saved.Position = 0;
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read);
        using var reader = new StreamReader(zip.GetEntry("ppt/slides/slide1.xml")!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    [Fact]
    public void A_long_chain_of_parent_styles_is_read_in_proportion_to_its_length()
    {
        Assert.Equal(50, Slide(Chain(50)).Split("FF0000").Length - 1);
        Growth.AssertLinear(250, count =>
        {
            byte[] odp = Chain(count);
            return () => Slide(odp);
        });
    }
}
