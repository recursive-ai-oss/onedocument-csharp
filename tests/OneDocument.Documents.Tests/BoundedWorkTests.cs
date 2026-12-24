using System.Text;
using RecursiveAI.OneDocument.Inspection;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Documents.Tests;

// Inputs that made an operation's work grow with the square of their size or worse.
public class BoundedWorkTests
{
    private const string Header = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";

    private static string Run(string content) => "<w:r>" + content + "</w:r>";

    private static string Mark(string type) => Run("<w:fldChar w:fldCharType=\"" + type + "\"/>");

    private static string Code(string text) => Run("<w:instrText xml:space=\"preserve\">" + text + "</w:instrText>");

    private static string NestedFields(int levels, bool closed) =>
        "<w:p>" + string.Concat(Enumerable.Repeat(Mark("begin") + Code(" IF "), levels)) + Run("<w:t>secret</w:t>") +
        (closed ? string.Concat(Enumerable.Repeat(Mark("separate") + Mark("end"), levels)) : string.Empty) + "</w:p>";

    [Theory]
    [InlineData(257, true, 256)]
    [InlineData(1000, false, 256)]
    [InlineData(9, true, 8)]
    public void Replace_and_redact_refuse_fields_nested_past_the_limit(int levels, bool closed, int limit)
    {
        var context = new OpenContext(new OfficeLimits { MaxRecursionDepth = limit });
        using Document d = Document.FromPackage(TestDocs.Package(NestedFields(levels, closed)), context);
        string before = d.MainMarkup.Root.OuterXml;

        var e = Assert.Throws<OfficeLimitException>(() => d.Replace("secret", "x"));
        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        Assert.Equal("/word/document.xml", e.Location.Container);
        Assert.True(e.Location.Offset > 0);
        Assert.Equal(before, d.MainMarkup.Root.OuterXml);

        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("secret"));
        e = Assert.Throws<OfficeLimitException>(() => d.Redact(plan, new MemoryStream()));
        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        Assert.Equal("/word/document.xml", e.Location.Container);

        // Reading the text does not follow the fields and still works.
        Assert.Contains("secret", d.ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Replace_and_redact_take_fields_nested_as_deep_as_the_limit(bool closed)
    {
        using Document d = Document.FromPackage(TestDocs.Package(NestedFields(256, closed)));
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("secret"));
        d.Redact(plan, new MemoryStream());
        d.Replace("secret", "x");
        Assert.Contains("x", d.ExtractText(), StringComparison.Ordinal);
    }

    private static string StyleChain(int length, string root = "") => string.Concat(Enumerable.Range(0, length).Select(i =>
        $"<w:style w:type=\"paragraph\" w:styleId=\"s{i}\"><w:name w:val=\"s{i}\"/>" + (i + 1 < length ? $"<w:basedOn w:val=\"s{i + 1}\"/>" : root) + "</w:style>"));

    private const string Styled = "<w:p><w:pPr><w:pStyle w:val=\"s0\"/></w:pPr><w:r><w:t>text</w:t></w:r></w:p>";

    [Fact]
    public void Splitting_keeps_a_chain_of_styles_as_long_as_the_limit()
    {
        using Document d = TestDocs.Open(Styled, StyleChain(256));
        var piece = Assert.Single(d.SplitByHeading(1).Pieces);
        Assert.Equal(256, piece.Document.Styles.Styles.Count);
    }

    [Theory]
    [InlineData(257)]
    [InlineData(4000)]
    public void Splitting_refuses_a_longer_chain_of_styles(int length)
    {
        using Document d = TestDocs.Open(Styled, StyleChain(length));
        var e = Assert.Throws<OfficeLimitException>(() => d.SplitByHeading(1));
        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
    }

    [Theory]
    [InlineData(10, true)]
    [InlineData(256, true)]
    [InlineData(257, false)]
    [InlineData(4000, false)]
    public void Opendocument_export_follows_a_chain_of_styles_as_far_as_the_limit(int length, bool heading)
    {
        using Document d = TestDocs.Open(Styled, StyleChain(length, "<w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr>"));
        var file = new MemoryStream();
        d.SaveAs(file, OfficeFormat.Odt);
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(file.ToArray()));
        using var reader = new StreamReader(zip.GetEntry("content.xml")!.Open(), Encoding.UTF8);
        string content = reader.ReadToEnd();
        Assert.Equal(heading, content.Contains("<text:h ", StringComparison.Ordinal));
        Assert.Contains("text", content, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(3)]
    [InlineData(2000)]
    public void Sanitising_removes_a_chain_of_header_parts(int length)
    {
        const string relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
        InMemoryPackage package = TestDocs.Package(
            "<w:p><w:r><w:t>body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId9\"/></w:sectPr>");
        for (int i = 0; i < length; i++)
        {
            package.AddPart($"/word/header{i}.xml", Header, Encoding.UTF8.GetBytes($"<w:hdr xmlns:w=\"{TestDocs.WNs}\"><w:p><w:r><w:t>h{i}</w:t></w:r></w:p></w:hdr>"));
            if (i + 1 < length)
            {
                package.SetRelationships($"/word/header{i}.xml", [new Relationship("rId1", relationship, $"header{i + 1}.xml")]);
            }
        }

        package.SetRelationships("/word/document.xml", [new Relationship("rId9", relationship, "header0.xml")]);
        using Document d = Document.FromPackage(package);

        d.Sanitize(SanitizeOptions.Only(InspectionCategory.HeadersFooters));

        Assert.DoesNotContain(d.Package.Parts, p => p.ContentType == Header);
        Assert.Empty(d.Package.GetRelationships("/word/document.xml"));
        Assert.DoesNotContain("headerReference", d.MainMarkup.Root.OuterXml, StringComparison.Ordinal);
    }
}
