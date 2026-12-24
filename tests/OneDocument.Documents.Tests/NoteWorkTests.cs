using System.Text;
using RecursiveAI.OneDocument.Documents.Notes;

namespace RecursiveAI.OneDocument.Documents.Tests;

// A note is found by its id once for each reference: each search may not read all the notes.
public sealed class NoteWorkTests
{
    [Theory]
    [InlineData(".html")]
    [InlineData(".odt")]
    [InlineData(".md")]
    [InlineData(".rtf")]
    [InlineData("append")]
    public void ExportingManyFootnotesTakesWorkInProportionToThem(string to) => WorkGrows.InProportion(Footnotes, to);

    [Fact]
    public void ANoteIsFoundByTheIdItHasNow()
    {
        using Document doc = Footnotes(3);
        NoteCollection notes = doc.Footnotes;
        Note two = notes.Find(2)!;
        Assert.Same(two, notes.Find(2));
        Assert.Same(two, notes.Find(2));

        two.Container.Node.SetAttribute(two.Container.Node.NamespaceUri, "id", "9", "w");
        Assert.Null(notes.Find(2));
        Assert.Same(two, notes.Find(9));
        Assert.Same(two, notes.Find(9));

        Note added = notes.Add("added");
        Assert.Same(added, notes.Find(added.Id));
        Assert.Same(added, notes.Find(added.Id));

        Assert.True(notes.Remove(two));
        Assert.Null(notes.Find(9));
        Assert.Null(notes.Find(9));
    }

    private static Document Footnotes(int count)
    {
        var rtf = new StringBuilder("{\\rtf1\\ansi ");
        for (int i = 0; i < count; i++)
        {
            rtf.Append("a{\\footnote n}\\par ");
        }

        return WorkGrows.Rtf(rtf.Append('}').ToString());
    }
}
