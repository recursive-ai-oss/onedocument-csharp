using System.Text;
using RecursiveAI.OneDocument.Documents.Comments;

namespace RecursiveAI.OneDocument.Documents.Tests;

// A comment is found by its id at each marker that names it: each search may not read all the comments.
public sealed class CommentWorkTests
{
    [Theory]
    [InlineData(".odt")]
    [InlineData(".rtf")]
    [InlineData("append")]
    public void ExportingManyCommentsTakesWorkInProportionToThem(string to) => WorkGrows.InProportion(Commented, to);

    [Fact]
    public void ACommentIsFoundByTheIdItHasNow()
    {
        using Document doc = Commented(3);
        CommentCollection comments = doc.Comments;
        Comment second = comments[1];
        long id = second.Id;
        Assert.Same(second, comments.Find(id));
        Assert.Same(second, comments.Find(id));

        second.Container.Node.SetAttribute(second.Container.Node.NamespaceUri, "id", "9", "w");
        Assert.Null(comments.Find(id));
        Assert.Same(second, comments.Find(9));
        Assert.Same(second, comments.Find(9));

        Run run = doc.Body.Blocks().OfType<Paragraph>().First().Runs().First();
        Comment added = comments.Add(run, run, "Ann", "added");
        Assert.Same(added, comments.Find(added.Id));
        Assert.Same(added, comments.Find(added.Id));

        Assert.True(comments.Remove(second));
        Assert.Null(comments.Find(9));
        Assert.Null(comments.Find(9));
    }

    private static Document Commented(int count)
    {
        var rtf = new StringBuilder("{\\rtf1\\ansi ");
        for (int i = 0; i < count; i++)
        {
            rtf.Append("a{\\*\\annotation c}\\par ");
        }

        return WorkGrows.Rtf(rtf.Append('}').ToString());
    }
}
