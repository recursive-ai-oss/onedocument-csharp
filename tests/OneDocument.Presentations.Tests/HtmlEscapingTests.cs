using RecursiveAI.OneDocument.Tests.Markup;

namespace RecursiveAI.OneDocument.Presentations.Tests;

/// <summary>A slide's title, text and table cells stay text in HTML.</summary>
public sealed class HtmlEscapingTests
{
    private static string Html(string value, OfficeFormat format)
    {
        using var ms = new MemoryStream();
        using (Presentation deck = Presentation.Create())
        {
            Slide slide = deck.AddSlide(Decks.Layout(deck, "Title and Content"));
            slide.Shapes[0].TextBody!.SetText(value);
            slide.Shapes[1].TextBody!.SetText(value);
            slide.AddTable([[value, "b"], ["c", value]], 36, 100, 400);
            deck.SaveAs(ms, format);
        }

        using Presentation back = Presentation.Open(new MemoryStream(ms.ToArray()));
        return back.ToHtml();
    }

    [Theory]
    [InlineData(OfficeFormat.Pptx)]
    [InlineData(OfficeFormat.Odp)]
    public void Slide_values_stay_text(OfficeFormat format)
    {
        foreach (string value in HtmlShape.Hostile)
        {
            string html = Html(value, format);
            HtmlShape.Of(html);
            Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<img", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<svg", html, StringComparison.OrdinalIgnoreCase);
        }
    }
}
