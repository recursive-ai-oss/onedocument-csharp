using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Presentations.Tests;

public class DeepInputTests
{
    [Theory]
    [InlineData(20, false, false)]
    [InlineData(5_000, false, true)]
    [InlineData(20, true, false)]
    [InlineData(5_000, true, true)]
    public void CopyingASlideFollowsAChainOfPartsOnlySoFar(int length, bool intoAnotherDeck, bool refused) => SmallStack.Run(() =>
    {
        const string relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
        using Presentation deck = Presentation.Create();
        deck.AddSlide("Title and Content");
        string slide = deck.Slides[0].PartName;
        for (int i = 0; i < length; i++)
        {
            deck.Package.AddPart($"/ppt/chain/p{i}.xml", "application/xml", "<a/>"u8.ToArray());
            if (i + 1 < length)
            {
                deck.Package.SetRelationships($"/ppt/chain/p{i}.xml", [new Relationship("rId1", relationship, $"p{i + 1}.xml")]);
            }
        }

        deck.Package.SetRelationships(slide, [.. deck.Package.GetRelationships(slide), new Relationship("rId99", relationship, "../chain/p0.xml")]);
        using Presentation other = Presentation.Create();
        Action copy = intoAnotherDeck ? () => other.InsertSlides([deck.Slides[0]]) : () => deck.DuplicateSlide(deck.Slides[0]);

        if (refused)
        {
            var e = Assert.Throws<OfficeLimitException>(copy);
            Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        }
        else
        {
            copy();
        }
    });
}
