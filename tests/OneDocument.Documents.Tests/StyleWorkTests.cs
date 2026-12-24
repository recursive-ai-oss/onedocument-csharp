using System.Text;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Documents.Styles;

namespace RecursiveAI.OneDocument.Documents.Tests;

// What the style sheet is asked for every paragraph and run may not be worked out from the start each time.
public sealed class StyleWorkTests
{
    [Theory]
    [InlineData("nwCell")] // applies to no cell here
    [InlineData("wholeTable")]
    [InlineData("firstCol")]
    public void TheRegionsOfATableStyleAreReadAndMergedOnce(string region)
    {
        Resolve(region, 8); // loads what is loaded once
        long few = Resolve(region, 8);
        long many = Resolve(region, 4000);
        Assert.True(many < few * 1.3, $"500 times the regions took {(double)many / few:0.0} times the memory traffic.");
    }

    // The memory traffic of formatting 200 cells of a table whose style has the given number of entries for one region.
    private static long Resolve(string region, int regions)
    {
        string style = "<w:style w:type=\"table\" w:styleId=\"T\"><w:name w:val=\"T\"/>" +
            string.Concat(Enumerable.Repeat($"<w:tblStylePr w:type=\"{region}\"><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:b/></w:rPr><w:tcPr><w:noWrap/></w:tcPr></w:tblStylePr>", regions)) + "</w:style>";
        var table = new StringBuilder("<w:tbl><w:tblPr><w:tblStyle w:val=\"T\"/><w:tblLook w:firstColumn=\"1\" w:noHBand=\"1\" w:noVBand=\"1\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>");
        table.Insert(table.Length, "<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr>", 200).Append("</w:tbl>");
        using Document doc = TestDocs.Open(table.ToString(), style);
        Table built = doc.Body.Blocks().OfType<Table>().Single();
        LogicalTable model = built.Logical();
        List<Run> runs = [.. built.Rows().SelectMany(r => r.Cells()).SelectMany(c => c.Paragraphs()).SelectMany(p => p.Runs())];
        Assert.Equal(200, runs.Count);
        Assert.Equal(regions, doc.Styles.Find("T")!.TableRegions.Count);
        Assert.Equal(region != "nwCell", runs[0].ResolvedProperties.Flag("b") == true);
        foreach (LogicalCell cell in model.Cells.Take(2))
        {
            _ = doc.Styles.ResolveTableCell(built, model, cell);
        }

        _ = built.Rows().First().Cells().First().Paragraphs().First().ResolvedProperties;

        long bytes = GC.GetAllocatedBytesForCurrentThread();
        foreach (Run run in runs)
        {
            _ = run.ResolvedProperties;
        }

        foreach (LogicalCell cell in model.Cells)
        {
            _ = doc.Styles.ResolveTableCell(built, model, cell);
        }

        return GC.GetAllocatedBytesForCurrentThread() - bytes;
    }

    [Fact]
    public void TheRegionsOfATableStyleFollowAnEditBetweenTwoReads()
    {
        const string Styles = "<w:style w:type=\"table\" w:styleId=\"T\"><w:name w:val=\"T\"/></w:style>";
        using Document doc = TestDocs.Open("<w:tbl><w:tblPr><w:tblStyle w:val=\"T\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr></w:tbl>", Styles);
        StyleDefinition style = doc.Styles.Find("T")!;
        Run run = doc.Body.Blocks().OfType<Table>().Single().Rows().Single().Cells().Single().Paragraphs().Single().Runs().Single();
        Assert.Empty(style.TableRegions);
        Assert.NotEqual(true, run.ResolvedProperties.Flag("b"));

        style.Markup.Node.AppendXml("<w:tblStylePr w:type=\"wholeTable\"><w:rPr><w:b/></w:rPr></w:tblStylePr>"u8.ToArray());

        Assert.Equal("wholeTable", Assert.Single(style.TableRegions).Type);
        Assert.True(run.ResolvedProperties.Flag("b"));
    }

    [Fact]
    public void AChainOfStylesIsFollowedToTheDepthLimitAndReportedOnce()
    {
        var defects = new DefectCollection();
        using Document doc = TestDocs.Open("<w:p><w:pPr><w:pStyle w:val=\"s256\"/></w:pPr></w:p><w:p><w:pPr><w:pStyle w:val=\"s257\"/></w:pPr></w:p><w:p><w:pPr><w:pStyle w:val=\"s999\"/></w:pPr></w:p>", Chain(1000), defects: defects);
        List<Paragraph> paragraphs = [.. doc.Body.Blocks().OfType<Paragraph>()];

        // 256 references reach the first style of the chain, and with it its alignment; one more does not.
        Assert.Equal("center", paragraphs[0].ResolvedProperties.Value("jc"));
        Assert.DoesNotContain(defects, d => d.Code == "docx.style-chain-too-long");
        Assert.Null(paragraphs[1].ResolvedProperties.Value("jc"));
        Assert.Null(paragraphs[2].ResolvedProperties.Value("jc"));
        Assert.Equal(257, doc.Styles.Find("s999")!.Lineage.Count);
        Assert.Equal("s743", doc.Styles.Find("s999")!.Lineage[0].Id);
        Defect defect = Assert.Single(defects, d => d.Code == "docx.style-chain-too-long");
        Assert.Equal("/word/styles.xml", defect.Location.Container);
        Assert.True(defect.Location.Offset > 0);
    }

    [Fact]
    public void AChainOfStylesFollowsAnEditBetweenTwoReads()
    {
        using Document doc = TestDocs.Open("<w:p/>", Chain(3));
        StyleDefinition last = doc.Styles.Find("s2")!;
        Assert.Equal(["s0", "s1", "s2"], last.Lineage.Select(s => s.Id));

        doc.Styles.Find("s1")!.View.RemoveBasedOn();

        Assert.Equal(["s1", "s2"], last.Lineage.Select(s => s.Id));

        // A style that set nothing gets paragraph properties: they reach the styles based on it.
        Paragraph paragraph = doc.Body.Blocks().OfType<Paragraph>().Single();
        paragraph.StyleId = "s2";
        Assert.Null(paragraph.ResolvedProperties.Value("jc"));
        doc.Styles.Find("s1")!.Markup.Node.AppendXml("<w:pPr><w:jc w:val=\"right\"/></w:pPr>"u8.ToArray());
        Assert.Equal("right", paragraph.ResolvedProperties.Value("jc"));
    }

    [Fact]
    public void TheWorkOfALongChainOfStylesDoesNotGrowWithItsLength()
    {
        Format(300); // loads what is loaded once
        long few = Format(600);
        long many = Format(4800);
        Assert.True(many < few * 1.3, $"8 times the styles took {(double)many / few:0.0} times the memory traffic.");
    }

    // The memory traffic of formatting 50 paragraphs of the last style of a chain.
    private static long Format(int styles)
    {
        using Document doc = TestDocs.Open(string.Concat(Enumerable.Repeat($"<w:p><w:pPr><w:pStyle w:val=\"s{styles - 1}\"/></w:pPr></w:p>", 50)), Chain(styles));
        List<Paragraph> paragraphs = [.. doc.Body.Blocks().OfType<Paragraph>()];
        _ = paragraphs[0].ResolvedProperties;
        long bytes = GC.GetAllocatedBytesForCurrentThread();
        foreach (Paragraph paragraph in paragraphs)
        {
            _ = paragraph.ResolvedProperties;
        }

        return GC.GetAllocatedBytesForCurrentThread() - bytes;
    }

    // Styles s0, s1, ... each based on the one before; s0 centres.
    private static string Chain(int count) => string.Concat(Enumerable.Range(0, count).Select(i =>
        $"<w:style w:type=\"paragraph\" w:styleId=\"s{i}\"><w:name w:val=\"s{i}\"/>" +
        (i == 0 ? "<w:pPr><w:jc w:val=\"center\"/></w:pPr>" : $"<w:basedOn w:val=\"s{i - 1}\"/>") + "</w:style>"));
}
