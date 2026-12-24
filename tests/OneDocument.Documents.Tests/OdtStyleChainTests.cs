using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.TestSupport;

namespace RecursiveAI.OneDocument.Documents.Tests;

public class OdtStyleChainTests
{
    static OdtStyleChainTests() => DocumentFormats.Register(FormatRegistry.Default);

    private const string Ns =
        "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
        "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\"";

    private static byte[] Flat(string styles, string automatic, string body) => Encoding.UTF8.GetBytes(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document " + Ns + " office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\">" +
        "<office:styles>" + styles + "</office:styles><office:automatic-styles>" + automatic + "</office:automatic-styles><office:body><office:text>" + body + "</office:text></office:body></office:document>");

    private static string Style(string name, string family, string? parent, string inner) =>
        "<style:style style:name=\"" + name + "\" style:family=\"" + family + "\"" + (parent is null ? "" : " style:parent-style-name=\"" + parent + "\"") + ">" + inner + "</style:style>";

    private static (string Xml, bool Ring) Convert(byte[] odt)
    {
        using var saved = new MemoryStream();
        using Document doc = Document.Open(new MemoryStream(odt));
        doc.SaveAs(saved, OfficeFormat.Docx);
        saved.Position = 0;
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read);
        using var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open(), Encoding.UTF8);
        return (reader.ReadToEnd(), doc.Defects.Any(d => d.Code == "odf.style-cycle"));
    }

    private static byte[] Chain(int count, string family, bool automatic)
    {
        var styles = new StringBuilder();
        var body = new StringBuilder(family == "text" ? "<text:p>" : "");
        for (int i = 0; i < count; i++)
        {
            styles.Append(Style("s" + i, family, i == 0 ? null : "s" + (i - 1), "<style:text-properties fo:color=\"#000000\"/>"));
            body.Append(family == "text" ? "<text:span text:style-name=\"s" + i + "\">a</text:span>" : "<text:p text:style-name=\"s" + i + "\">a</text:p>");
        }

        body.Append(family == "text" ? "</text:p>" : "");
        return Flat(automatic ? "" : styles.ToString(), automatic ? styles.ToString() : "", body.ToString());
    }

    [Theory]
    [InlineData("paragraph", false)]
    [InlineData("paragraph", true)]
    [InlineData("text", true)]
    public void A_long_chain_of_parent_styles_is_read_in_proportion_to_its_length(string family, bool automatic) =>
        Growth.AssertLinear(500, count =>
        {
            byte[] odt = Chain(count, family, automatic);
            return () => Convert(odt);
        });

    [Fact]
    public void Automatic_styles_take_the_nearest_value_of_their_ancestors()
    {
        const string bold = "<style:text-properties fo:font-weight=\"bold\"/>";
        const string red = "<style:text-properties fo:color=\"#ff0000\"/>";
        const string blue = "<style:text-properties fo:color=\"#0000ff\"/>";
        byte[] odt = Flat("", Style("a", "paragraph", null, bold + "") + Style("b", "paragraph", "a", red) + Style("c", "paragraph", "b", "") + Style("d", "paragraph", "c", blue),
            "<text:p text:style-name=\"d\">one</text:p><text:p text:style-name=\"c\">two</text:p>");
        (string xml, bool ring) = Convert(odt);
        string[] paragraphs = xml.Split("</w:p>");
        Assert.Contains("<w:b/>", paragraphs[0], StringComparison.Ordinal);
        Assert.Contains("0000FF", paragraphs[0], StringComparison.Ordinal);
        Assert.Contains("<w:b/>", paragraphs[1], StringComparison.Ordinal);
        Assert.Contains("FF0000", paragraphs[1], StringComparison.Ordinal);
        Assert.False(ring);
    }

    [Fact]
    public void Each_style_of_a_ring_takes_its_own_values_first()
    {
        byte[] odt = Flat("", Style("a", "paragraph", "b", "<style:text-properties fo:color=\"#ff0000\"/>") +
            Style("b", "paragraph", "a", "<style:text-properties fo:color=\"#0000ff\" fo:font-weight=\"bold\"/>"),
            "<text:p text:style-name=\"a\">one</text:p><text:p text:style-name=\"b\">two</text:p>");
        (string xml, bool ring) = Convert(odt);
        string[] paragraphs = xml.Split("</w:p>");
        Assert.Contains("FF0000", paragraphs[0], StringComparison.Ordinal);
        Assert.Contains("<w:b/>", paragraphs[0], StringComparison.Ordinal);
        Assert.Contains("0000FF", paragraphs[1], StringComparison.Ordinal);
        Assert.True(ring);
    }
}
