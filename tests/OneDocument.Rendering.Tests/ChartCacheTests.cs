using System.Text;
using RecursiveAI.OneDocument.Charts;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;
using RecursiveAI.OneDocument.Rendering.Drawing;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Rendering.Presentations;
using RecursiveAI.OneDocument.Tools.ChartProbe;
using OneRender.Painting;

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

    // A Word page with three charts, each inline in a paragraph of its own.
    private static LayoutDocument Lay(string chartXml)
    {
        const string Drawing = "<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"3000000\" cy=\"2000000\"/><wp:docPr id=\"ID\" name=\"c\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rIdID\"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";
        int[] three = [1, 2, 3];
        byte[] bytes = TestDocx.Bytes(
            string.Concat(three.Select(i => Drawing.Replace("ID", i.ToString(System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal))),
            extraRels: string.Concat(three.Select(i => $"<Relationship Id=\"rId{i}\" Type=\"{TestDocx.R}/chart\" Target=\"charts/chart{i}.xml\"/>")),
            extraParts: [.. three.Select(i => ($"word/charts/chart{i}.xml", Encoding.UTF8.GetBytes(chartXml)))],
            extraTypes: string.Concat(three.Select(i => $"<Override PartName=\"/word/charts/chart{i}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>")));
        Document document = Document.Open(new MemoryStream(bytes)); // painting reads parts, so it stays open
        return LayoutEngine.Layout(document);
    }

    private static (int Commands, bool Refused) Paint(LayoutDocument layout)
    {
        var notes = new List<DrawingNote>();
        DisplayList list = LayoutPainter.Paint(layout.Pages[0], new PaintOptions { DrawingNotes = notes });
        return (list.Count, notes.Exists(n => n.Code == ChartCache.RereadLimitNote));
    }

    // Charts too large to keep are read again for each output, however often the same layout is painted.
    [Fact]
    public void PaintingALayoutAgainNeverLosesAChart()
    {
        // Each of the two series claims two million points, so only one of the three charts can be kept.
        const string Series = "<c:ser><c:idx val=\"0\"/><c:val><c:numLit><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numLit></c:val><c:bubbleSize><c:numLit><c:ptCount val=\"2000000\"/></c:numLit></c:bubbleSize></c:ser>";
        LayoutDocument layout = Lay("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart><c:plotArea><c:barChart><c:barDir val=\"col\"/>" + Series + Series + "<c:axId val=\"1\"/><c:axId val=\"2\"/></c:barChart><c:catAx><c:axId val=\"1\"/><c:crossAx val=\"2\"/></c:catAx><c:valAx><c:axId val=\"2\"/><c:crossAx val=\"1\"/></c:valAx></c:plotArea></c:chart></c:chartSpace>");
        (int Commands, bool Refused) first = Paint(layout);
        Assert.False(first.Refused);
        for (int i = 0; i < 12; i++)
        {
            Assert.Equal(first, Paint(layout));
        }
    }

    [Fact]
    public void PagesOfOneLayoutCanBePaintedFromSeveralThreads()
    {
        string chart = ChartSamples.All().First(s => s.Name == "line").Xml;
        for (int round = 0; round < 20; round++)
        {
            LayoutDocument layout = Lay(chart);
            var painted = new (int, bool)[16];
            Parallel.For(0, painted.Length, new ParallelOptions { MaxDegreeOfParallelism = 8 }, i => painted[i] = Paint(layout));
            Assert.All(painted, p => Assert.Equal(painted[0], p));
        }
    }

    // A theme override is parsed again with its chart, so it counts towards what reading that chart again costs.
    [Fact]
    public void AThemeOverrideCountsAsPartOfItsChart()
    {
        var deck = new TestPptx.Deck();
        deck.Slides.Add(new TestPptx.SlideSpec
        {
            Shapes = string.Concat(Enumerable.Range(0, 6).Select(i => Frame(10 + i, "rId31"))),
            Relationships = [("rId31", "chart", "../charts/chart1.xml", false)],
        });
        deck.Media["ppt/charts/chart1.xml"] = Encoding.UTF8.GetBytes(ChartSamples.All().First(s => s.Name == "line").Xml);
        deck.Media["ppt/charts/_rels/chart1.xml.rels"] = Encoding.UTF8.GetBytes(
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride\" Target=\"../theme/override1.xml\"/></Relationships>");
        deck.Media["ppt/theme/override1.xml"] = Encoding.UTF8.GetBytes(
            "<a:themeOverride xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><!--" + new string('x', 400_000) + "--></a:themeOverride>");
        using Presentation presentation = Presentation.Open(new MemoryStream(TestPptx.Build(deck)));

        // Nothing kept, and 250,000 to spare for reading again: the override alone is 100,000, so two more reads and no third.
        (int reads, int noted) = Render(presentation, () => new ChartCache(heldLimit: 0, rereadLimit: 250_000));
        Assert.Equal(3, reads);
        Assert.True(noted > 0);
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
        Assert.Equal((12, 0), Render(presentation, () => new ChartCache(heldLimit: 0)));

        // Nothing kept and nothing to spare for reading again: each chart is drawn once and the other frames are left out, with one note.
        (int reads, int noted) = Render(presentation, () => new ChartCache(heldLimit: 0, rereadLimit: 0));
        Assert.Equal(2, reads);
        Assert.True(noted > 0);
    }
}
