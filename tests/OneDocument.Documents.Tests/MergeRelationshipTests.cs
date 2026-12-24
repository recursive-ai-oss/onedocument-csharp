using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Documents.Tests;

// The parts an append creates on the way (here the list definitions) may not replace the relationships added before them.
public sealed class MergeRelationshipTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ALinkCopiedBeforeAListKeepsItsRelationship(bool toItself)
    {
        using Document source = Document.ParseMarkdown("[a link](https://example.com/)\n\n- item\n");
        using Document other = Document.Create();
        Document target = toItself ? source : other;
        target.Append(source);

        var saved = new MemoryStream();
        target.SaveAs(saved, OfficeFormat.Docx);
        saved.Position = 0;
        using Document again = Document.Open(saved);
        IReadOnlyList<Relationship> relationships = again.Package.GetRelationships("/word/document.xml");
        Assert.Contains(relationships, r => r.Target == "https://example.com/");
        Assert.Contains(relationships, r => r.Type.EndsWith("/numbering", StringComparison.Ordinal));
        Assert.Equal(relationships.Count, relationships.Select(r => r.Id).Distinct().Count());
    }
}
