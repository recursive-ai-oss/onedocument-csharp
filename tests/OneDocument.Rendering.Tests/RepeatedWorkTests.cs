using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Rendering.Drawing;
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

    private static string Picture(int id, string effects) =>
        $"<p:pic><p:nvPicPr><p:cNvPr id=\"{id}\" name=\"Picture {id}\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"rId30\">{effects}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1270000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";

    private static int Images(int slides, params string[] effects)
    {
        var deck = new TestPptx.Deck();
        for (int i = 0; i < slides; i++)
        {
            deck.Slides.Add(new TestPptx.SlideSpec
            {
                Shapes = string.Concat(effects.Select((e, n) => Picture(2 + n, e))),
                Relationships = [("rId30", "image", "../media/image1.png", false)],
            });
        }

        deck.Media["ppt/media/image1.png"] = DrawingSamples.Png();
        using Presentation presentation = Presentation.Open(new MemoryStream(TestPptx.Build(deck)));
        using var pdf = new MemoryStream();
        PresentationRenderer.WritePdf(presentation, pdf, new PresentationRenderOptions { Fonts = TestFonts.Library, Compress = false });
        return System.Text.RegularExpressions.Regex.Count(Encoding.Latin1.GetString(pdf.ToArray()), "/Subtype ?/Image");
    }

    [Fact]
    public void APictureShownOnManySlidesIsStoredOnce()
    {
        int plain = Images(1, string.Empty);
        Assert.True(plain > 0);
        Assert.Equal(plain, Images(5, string.Empty));

        // A recoloured copy is a picture of its own, also stored once.
        int both = Images(1, string.Empty, "<a:grayscl/>");
        Assert.True(both > plain);
        Assert.Equal(both, Images(5, string.Empty, "<a:grayscl/>"));
    }

    [Fact]
    public void ARecolouringNamesTheColoursItComesTo()
    {
        const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        static MarkupNode Root(string xml)
        {
            Assert.True(MarkupDocument.TryParse(Encoding.UTF8.GetBytes(xml), out MarkupDocument? doc, null, null));
            return doc!.Root;
        }

        List<MarkupNode> effects = [Root($"<a:duotone xmlns:a=\"{A}\"><a:schemeClr val=\"tx1\"/><a:schemeClr val=\"bg1\"/></a:duotone>")];
        Drawing.ColorMap swapped = Drawing.ColorMap.Read(Root("<m tx1=\"lt1\" bg1=\"dk1\"/>"));
        Assert.NotEqual(ImageEffects.Colors(effects, new ColorResolver()), ImageEffects.Colors(effects, new ColorResolver(map: swapped)));
    }
}
