using System.Text;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Documents.Tests;

// Inputs that made an operation's work grow with the square of their size or worse.
public class BoundedWorkTests
{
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
}
