namespace RecursiveAI.OneDocument.Presentations.Tests;

public sealed class MarkdownHiddenSlideTests
{
    [Fact]
    public void Hidden_slides_are_not_written_and_the_others_keep_their_numbers()
    {
        using Presentation deck = Presentation.Create();
        foreach (string title in new[] { "first", "secret", "third" })
        {
            deck.AddSlide(Decks.Layout(deck, "Title and Content")).Shapes[0].TextBody!.SetText(title);
        }

        deck.Slides[1].IsHidden = true;
        string md = deck.ToMarkdown();
        Assert.Contains("## Slide 1: first", md, StringComparison.Ordinal);
        Assert.Contains("## Slide 3: third", md, StringComparison.Ordinal);
        Assert.DoesNotContain("Slide 2", md, StringComparison.Ordinal);
        Assert.DoesNotContain("secret", md, StringComparison.Ordinal);
        Assert.Equal(1, deck.ExportLoss!.CountOf("loss.hidden-slides"));
        Assert.Equal("Hidden slides are not written.", deck.ExportLoss.Items.Single(i => i.Code == "loss.hidden-slides").Message);
    }
}
