using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Rendering.Presentations;

namespace RecursiveAI.OneDocument.Rendering.Tests;

// What many shapes or cells share is worked out once in a rendering, not once for each of them. The tests count the work.
public sealed class RepeatedWorkTests
{
    private static (RenderSession Session, Presentation Presentation) Paint(TestPptx.Deck deck)
    {
        Presentation presentation = Presentation.Open(new MemoryStream(TestPptx.Build(deck)));
        var session = new RenderSession(presentation, new PresentationRenderOptions { Fonts = TestFonts.Library });
        foreach (var page in session.Enumerate(out _))
        {
            session.PaintPage(page);
        }

        return (session, presentation);
    }

    [Theory]
    [InlineData(4)]
    [InlineData(40)]
    public void ALayoutAndItsMasterAreReadForPlaceholdersOnce(int count)
    {
        string Shapes(string spPr) => string.Concat(Enumerable.Range(0, count)
            .Select(i => TestPptx.Placeholder(10 + i, $"idx=\"{i + 1}\"", TestPptx.P("x"), spPr: spPr)));
        var deck = new TestPptx.Deck { LayoutShapes = Shapes(TestPptx.Xfrm(10, 10, 100, 20)) };
        for (int i = 0; i < 3; i++)
        {
            deck.Slides.Add(new TestPptx.SlideSpec { Shapes = Shapes("<p:spPr/>") });
        }

        (RenderSession session, Presentation presentation) = Paint(deck);
        using (presentation)
        {
            Assert.Equal(2, session.PlaceholderPartsRead);
        }
    }
}
