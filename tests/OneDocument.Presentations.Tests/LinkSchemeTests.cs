namespace RecursiveAI.OneDocument.Presentations.Tests;

/// <summary>A slide's text is text in HTML and Markdown: neither writer makes links or pictures of it.</summary>
public sealed class LinkSchemeTests
{
    [Fact]
    public void Slide_text_stays_text()
    {
        using Presentation deck = Presentation.Create();
        Slide slide = deck.AddSlide(Decks.Layout(deck, "Title and Content"));
        slide.Shapes[0].TextBody!.SetText("<a href=\"javascript:alert(1)\">x</a>");
        slide.Shapes[1].TextBody!.SetText("[y](javascript:alert(1)) <javascript:alert(1)>");
        Assert.DoesNotContain("<a ", deck.ToHtml(), StringComparison.Ordinal);
        slide.Shapes[1].TextBody!.AddParagraph("www.a.example<img>");
        string md = deck.ToMarkdown();
        Assert.Contains("www\\.a.example\\<img\\>", md, StringComparison.Ordinal);
        Assert.DoesNotContain("<a ", md.Replace("\\<a ", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal);
        Assert.DoesNotContain("[y]", md, StringComparison.Ordinal);
        Assert.DoesNotContain(" <javascript", md, StringComparison.Ordinal);
    }
}
