using System.Text;
using RecursiveAI.OneDocument.Formats;

namespace RecursiveAI.OneDocument.Documents.Tests;

public class OdtRepeatedDeletionTests
{
    static OdtRepeatedDeletionTests() => DocumentFormats.Register(FormatRegistry.Default);

    private static byte[] Flat(string region, string body) => Encoding.UTF8.GetBytes(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" " +
        "office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:body><office:text><text:tracked-changes><text:changed-region text:id=\"c\"><text:deletion>" +
        region + "</text:deletion></text:changed-region></text:tracked-changes>" + body + "</office:text></office:body></office:document>");

    private static string Marks(int count) => "<text:p>" + string.Concat(Enumerable.Repeat("<text:change text:change-id=\"c\"/>", count)) + "</text:p>";

    private static void Open(byte[] file)
    {
        using Document document = Document.Open(new MemoryStream(file));
        _ = document.Paragraphs.Count();
    }

    [Fact]
    public void A_deletion_named_thousands_of_times_is_refused_instead_of_written_thousands_of_times()
    {
        byte[] file = Flat(string.Concat(Enumerable.Repeat("<text:p>a</text:p>", 4000)), Marks(4000));
        Assert.Throws<OfficeLimitException>(() => Open(file));
    }

    [Fact]
    public void A_deletion_that_names_itself_twice_ends_at_a_limit()
    {
        byte[] file = Flat("<text:p><text:change text:change-id=\"c\"/><text:change text:change-id=\"c\"/></text:p>", Marks(1));
        Assert.ThrowsAny<OfficeException>(() => Open(file));
    }

    [Fact]
    public void A_deletion_named_a_few_times_is_written_each_time() => Open(Flat("<text:p>gone</text:p>", Marks(3)));
}
