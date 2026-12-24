using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Documents.Tests;

public class DeepInputTests
{
    [Theory]
    [InlineData(86)]
    [InlineData(257)]
    [InlineData(100_000)]
    [InlineData(2_000_000_000)]
    [InlineData(int.MaxValue)]
    public void A_binary_file_that_claims_a_huge_table_depth_is_refused(int depth) => SmallStack.Run(() =>
    {
        byte[] file = BinaryWithTableDepth(depth);

        var e = Assert.Throws<OfficeLimitException>(() => Document.Open(new MemoryStream(file)).Paragraphs.Count());
        // The converter opens one level at a time and stops at the first one the part could not hold.
        Assert.Equal(nameof(OfficeLimits.MaxXmlDepth), e.LimitName);
    });

    [Theory]
    [InlineData(-1)]
    [InlineData(int.MinValue)]
    public void A_binary_file_with_a_table_depth_below_zero_is_read(int depth)
    {
        using Document d = Document.Open(new MemoryStream(BinaryWithTableDepth(depth)));
        Assert.Contains(d.Paragraphs, p => p.Text == "cell");
    }

    private static byte[] BinaryWithTableDepth(int depth)
    {
        var builder = new DocBuilder().Piece("cell\r\u0007after\r");
        builder.ParaRuns.Add(new DocBuilder.ParaProps(4, 0, DocBuilder.Cat(DocBuilder.Sprm(0x2416, 1), DocBuilder.Sprm(0x6649, BitConverter.GetBytes(depth)), DocBuilder.Sprm(0x244B, 1))));
        builder.ParaRuns.Add(new DocBuilder.ParaProps(5, 0, DocBuilder.Cat(DocBuilder.Sprm(0x2416, 1), DocBuilder.Sprm(0x2417, 1))));
        return builder.Build();
    }

    [Theory]
    [InlineData(20, false)]
    [InlineData(5_000, true)]
    public void Appending_follows_a_chain_of_styles_only_so_far(int length, bool refused) => SmallStack.Run(() =>
    {
        string styles = string.Concat(Enumerable.Range(0, length).Select(i =>
            $"<w:style w:type=\"paragraph\" w:styleId=\"s{i}\"><w:name w:val=\"s{i}\"/>" + (i + 1 < length ? $"<w:basedOn w:val=\"s{i + 1}\"/>" : string.Empty) + "</w:style>"));
        using Document source = Document.FromPackage(TestDocs.Package("<w:p><w:pPr><w:pStyle w:val=\"s0\"/></w:pPr><w:r><w:t>text</w:t></w:r></w:p>", styles));
        using Document target = Document.Create();

        Appends(target, source, refused);
    });

    [Theory]
    [InlineData(20, false)]
    [InlineData(5_000, true)]
    public void Appending_follows_a_chain_of_parts_only_so_far(int length, bool refused) => SmallStack.Run(() =>
    {
        const string relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
        InMemoryPackage package = TestDocs.Package(
            "<w:p><w:r><w:object><o:OLEObject xmlns:o=\"urn:schemas-microsoft-com:office:office\" r:id=\"rId9\"/></w:object></w:r></w:p>");
        for (int i = 0; i < length; i++)
        {
            package.AddPart($"/word/chain/p{i}.xml", "application/xml", "<a/>"u8.ToArray());
            if (i + 1 < length)
            {
                package.SetRelationships($"/word/chain/p{i}.xml", [new Relationship("rId1", relationship, $"p{i + 1}.xml")]);
            }
        }

        package.SetRelationships("/word/document.xml", [new Relationship("rId9", relationship, "chain/p0.xml")]);
        using Document source = Document.FromPackage(package);
        using Document target = Document.Create();

        Appends(target, source, refused);
    });

    // The walks over a part recurse as deeply as its elements nest, which a caller's limits or a thread with a small stack can make
    // deeper than the stack holds.
    [Theory]
    [InlineData("<w:ins w:id=\"1\" w:author=\"a\">", "</w:ins>", "<w:r><w:t>secret</w:t></w:r>", true)]
    [InlineData("<w:tbl><w:tr><w:tc>", "<w:p/></w:tc></w:tr></w:tbl>", "<w:p><w:r><w:t>secret</w:t></w:r></w:p>", false)]
    public void Elements_nested_past_the_stack_are_refused(string open, string close, string inner, bool inParagraph) => SmallStack.Run(
        () =>
        {
            var limits = new OfficeLimits { MaxXmlDepth = 40_000, MaxRecursionDepth = 40_000 };
            string body = string.Concat(Enumerable.Repeat(open, 8_000)) + inner + string.Concat(Enumerable.Repeat(close, 8_000));
            InMemoryPackage package = TestDocs.Package(inParagraph ? "<w:p>" + body + "</w:p>" : body);
            using Document d = Document.FromPackage(package, new OpenContext(limits));

            foreach (OfficeFormat format in (OfficeFormat[])[OfficeFormat.Rtf, OfficeFormat.Html, OfficeFormat.Odt])
            {
                Assert.Throws<OfficeLimitException>(() => d.SaveAs(new MemoryStream(), format));
            }

            Assert.Throws<OfficeLimitException>(() => d.CheckAccessibility());
            using Document target = Document.Create();
            Assert.Throws<OfficeLimitException>(() => target.Append(d));
        },
        256 << 10);

    private static void Appends(Document target, Document source, bool refused)
    {
        if (refused)
        {
            var e = Assert.Throws<OfficeLimitException>(() => target.Append(source));
            Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        }
        else
        {
            target.Append(source);
            Assert.NotEmpty(target.Paragraphs);
        }
    }
}
