using System.Text;
using RecursiveAI.OneDocument.Charts;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Rendering.Presentations;
using RecursiveAI.OneDocument.Tools.ChartProbe;

namespace RecursiveAI.OneDocument.Rendering.Tests;

// A chart part is read once per rendering however many frames show it, and what is kept of many charts is bounded.
public sealed class ChartCacheTests
{
    private static string Frame(int id, string relationship) =>
        $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"{id}\" name=\"Chart {id}\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"3000000\" cy=\"2000000\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"{relationship}\"/></a:graphicData></a:graphic></p:graphicFrame>";

    // Two slides, each with three frames of the first chart and three of the second.
    private static Presentation Open()
    {
        var deck = new TestPptx.Deck();
        string shapes = string.Concat(Enumerable.Range(0, 6).Select(i => Frame(10 + i, i % 2 == 0 ? "rId31" : "rId32")));
        for (int i = 0; i < 2; i++)
        {
            deck.Slides.Add(new TestPptx.SlideSpec
            {
                Shapes = shapes,
                Relationships = [("rId31", "chart", "../charts/chart1.xml", false), ("rId32", "chart", "../charts/chart2.xml", false)],
            });
        }

        byte[] chart = Encoding.UTF8.GetBytes(ChartSamples.All().First(s => s.Name == "line").Xml);
        deck.Media["ppt/charts/chart1.xml"] = chart;
        deck.Media["ppt/charts/chart2.xml"] = chart;
        return Presentation.Open(new MemoryStream(TestPptx.Build(deck)));
    }

    private static (int Reads, int NotPainted) Render(Presentation presentation, Func<ChartCache>? cache = null)
    {
        var session = new RenderSession(presentation, new PresentationRenderOptions());
        if (cache is not null)
        {
            session.Charts = cache();
        }

        foreach (var page in session.Enumerate(out _))
        {
            session.PaintPage(page);
        }

        return (session.Charts.Reads, session.Notes.Count(n => n.Code == ChartCache.RereadLimitNote));
    }

    [Fact]
    public void APartIsReadOncePerRendering()
    {
        using Presentation presentation = Open();
        Assert.Equal((2, 0), Render(presentation));
    }

    [Fact]
    public void ChartsThatAreNotKeptAreReadAgainUpToALimit()
    {
        using Presentation presentation = Open();

        // Nothing kept: every frame reads its chart again.
        Assert.Equal((12, 0), Render(presentation, () => new ChartCache(presentation.Package, heldLimit: 0)));

        // Nothing kept and nothing to spare for reading again: each chart is drawn once and the other frames are left out, with one note.
        (int reads, int noted) = Render(presentation, () => new ChartCache(presentation.Package, heldLimit: 0, rereadLimit: 0));
        Assert.Equal(2, reads);
        Assert.True(noted > 0);
    }
}
