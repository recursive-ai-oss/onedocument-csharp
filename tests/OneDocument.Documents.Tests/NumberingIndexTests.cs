using System.Text;
using RecursiveAI.OneDocument.Documents.Numbering;
using RecursiveAI.OneDocument.Schema;

namespace RecursiveAI.OneDocument.Documents.Tests;

// Instances, definitions and overrides are remembered between reads; an edit of the numbering part has to show at the next one.
public class NumberingIndexTests
{
    private static string Abstract(int id, string text) =>
        $"<w:abstractNum w:abstractNumId=\"{id}\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"{text}\"/></w:lvl></w:abstractNum>";

    [Fact]
    public void LookupsFollowEditsBetweenTwoReads()
    {
        using Document doc = TestDocs.Open(
            "<w:p/>",
            numberingXml: Abstract(1, "%1.") + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"1\"/></w:num>");
        NumberingDefinitions numbering = doc.Numbering;
        Assert.Equal("%1.", numbering.GetLevel(1, 0)!.Text);
        Assert.Null(numbering.FindInstance(2));
        Assert.Null(numbering.FindAbstract(2));

        void Append(MarkupRef to, string xml) => to.Node.AppendXml(Encoding.UTF8.GetBytes(xml));
        Append(numbering.Markup, Abstract(2, "(%1)"));
        Append(numbering.Markup, "<w:num w:numId=\"2\"><w:abstractNumId w:val=\"2\"/></w:num>");
        Assert.Equal("(%1)", numbering.GetLevel(2, 0)!.Text);
        Assert.NotNull(numbering.FindAbstract(2));

        Append(numbering.FindInstance(1)!.Markup, "<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"7\"/></w:lvlOverride>");
        Assert.Equal(7, numbering.GetLevel(1, 0)!.Start);

        numbering.FindInstance(1)!.Markup.Node.Remove();
        Assert.Null(numbering.FindInstance(1));
        Assert.Null(numbering.GetLevel(1, 0));
    }
}
