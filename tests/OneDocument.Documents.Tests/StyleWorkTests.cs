using System.Text;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Documents.Styles;
using RecursiveAI.OneDocument.Operations;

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

    [Fact]
    public void TheDefaultStyleIsNotLookedForAmongAllStylesAtEachCall()
    {
        AskForDefaults(8); // loads what is loaded once
        long few = AskForDefaults(500);
        long many = AskForDefaults(4000);
        Assert.True(many < few * 1.3 + 4096, $"8 times the styles took {(double)many / few:0.0} times the memory traffic.");
    }

    // The memory traffic of asking 200 times for the default of a type that none of the styles is.
    private static long AskForDefaults(int styles)
    {
        using Document doc = TestDocs.Open("<w:p/>", string.Concat(Enumerable.Range(0, styles).Select(i =>
            $"<w:style w:type=\"paragraph\" w:default=\"0\" w:styleId=\"s{i}\"/>")));
        _ = doc.Styles.Default(StyleType.Paragraph);
        long bytes = GC.GetAllocatedBytesForCurrentThread();
        for (int i = 0; i < 200; i++)
        {
            Assert.Null(doc.Styles.Default(StyleType.Paragraph));
        }

        return GC.GetAllocatedBytesForCurrentThread() - bytes;
    }

    [Fact]
    public void TheDefaultStyleFollowsEditsBetweenTwoReads()
    {
        using Document doc = TestDocs.Open("<w:p/>", "<w:style w:type=\"paragraph\" w:styleId=\"a\"/><w:style w:type=\"paragraph\" w:styleId=\"b\"/>");
        StyleSheet sheet = doc.Styles;
        string? Current() => sheet.Default(StyleType.Paragraph)?.Id;
        StyleDefinition a = sheet.Find("a")!;
        StyleDefinition b = sheet.Find("b")!;
        Assert.Null(Current());

        b.Markup.Node.SetAttribute(TestDocs.WNs, "default", "1");
        Assert.Equal("b", Current());
        a.Markup.Node.SetAttribute(TestDocs.WNs, "default", "1");
        Assert.Equal("a", Current()); // the first in file order
        a.Markup.Node.SetAttribute(TestDocs.WNs, "type", "character");
        Assert.Equal("b", Current());
        Assert.Equal("a", sheet.Default(StyleType.Character)?.Id);
        b.Markup.Node.SetAttribute(TestDocs.WNs, "default", "0");
        Assert.Null(Current());

        sheet.AddStyle("c", "c", StyleType.Paragraph).Markup.Node.SetAttribute(TestDocs.WNs, "default", "1");
        Assert.Equal("c", Current());
        sheet.Find("c")!.Markup.Node.Remove();
        sheet.Invalidate();
        Assert.Null(Current());
    }

    [Fact]
    public void AppendingStylesTakesWorkThatGrowsWithTheirNumber()
    {
        AppendStyles(8); // loads what is loaded once
        long few = AppendStyles(250);
        long many = AppendStyles(2000);
        Assert.True(many < few * 8 * 1.3, $"8 times the styles took {(double)many / few:0.0} times the memory traffic.");
    }

    // The memory traffic of appending a document with the given number of styles, half of them known to the destination by name
    // and defined differently there, each used by one paragraph.
    private static long AppendStyles(int count)
    {
        static string Style(int i, string alignment) =>
            $"<w:style w:type=\"paragraph\" w:styleId=\"s{i}\"><w:name w:val=\"n{i}\"/><w:pPr><w:jc w:val=\"{alignment}\"/></w:pPr></w:style>";
        using Document source = TestDocs.Open(
            string.Concat(Enumerable.Range(0, count).Select(i => $"<w:p><w:pPr><w:pStyle w:val=\"s{i}\"/></w:pPr></w:p>")),
            string.Concat(Enumerable.Range(0, count).Select(i => Style(i, "center"))));
        using Document destination = TestDocs.Open("<w:p/>", string.Concat(Enumerable.Range(0, count / 2).Select(i => Style(i * 2, "right"))));
        long bytes = GC.GetAllocatedBytesForCurrentThread();
        destination.Append(source, new MergeOptions { Styles = StyleConflict.KeepBoth });
        bytes = GC.GetAllocatedBytesForCurrentThread() - bytes;
        Assert.Equal(count / 2 + count, destination.Styles.Styles.Count);
        return bytes;
    }

    [Theory]
    [InlineData(StyleConflict.KeepDestination)]
    [InlineData(StyleConflict.UseSource)]
    [InlineData(StyleConflict.KeepBoth)]
    public void AppendingMatchesStylesAsItAddsAndReplacesThem(StyleConflict conflict)
    {
        static string Style(string id, string? name, string alignment) =>
            $"<w:style w:type=\"paragraph\" w:styleId=\"{id}\">" + (name is null ? string.Empty : $"<w:name w:val=\"{name}\"/>") +
            $"<w:pPr><w:jc w:val=\"{alignment}\"/></w:pPr></w:style>";
        static string Body(params string[] ids) => string.Concat(ids.Select(id => $"<w:p><w:pPr><w:pStyle w:val=\"{id}\"/></w:pPr></w:p>"));

        // x and y share a name the destination does not have; u and v share one it does; w takes an id it has for another name.
        using Document source = TestDocs.Open(
            Body("x", "y", "u", "v", "w"),
            Style("x", "New", "center") + Style("y", "new", "center") + Style("u", "Old", "center") + Style("v", "OLD", "center") + Style("w", "Other", "center"));
        using Document destination = TestDocs.Open("<w:p/>", Style("o", "Old", "right") + Style("w", "Mine", "right"));

        destination.Append(source, new MergeOptions { Styles = conflict });

        List<string?> used = [.. destination.Body.Blocks().OfType<Paragraph>().Skip(1).Select(p => p.StyleId)];
        Assert.Equal("x", used[0]);
        Assert.Equal(conflict == StyleConflict.KeepBoth ? "y2" : "x", used[1]);
        Assert.Equal("w2", used[4]);
        Assert.Equal(conflict == StyleConflict.KeepBoth ? "u2" : "o", used[2]);
        Assert.Equal(conflict == StyleConflict.KeepBoth ? "v2" : "o", used[3]);
        Assert.Equal(conflict == StyleConflict.KeepBoth ? 7 : 4, destination.Styles.Styles.Count);
    }

    [Fact]
    public void TheChainsOfAThousandStylesAreFollowedOnceEach()
    {
        FormatEachStyle(300); // loads what is loaded once
        long few = FormatEachStyle(600);
        long many = FormatEachStyle(4800);
        Assert.True(many < few * 1.3, $"Asking again took {(double)many / few:0.0} times the memory traffic with 8 times the styles.");
    }

    // The memory traffic of formatting, a second time, 200 paragraphs in 200 styles at the far end of a chain.
    private static long FormatEachStyle(int styles)
    {
        using Document doc = TestDocs.Open(
            string.Concat(Enumerable.Range(styles - 200, 200).Select(i => $"<w:p><w:pPr><w:pStyle w:val=\"s{i}\"/></w:pPr></w:p>")),
            Chain(styles));
        List<Paragraph> paragraphs = [.. doc.Body.Blocks().OfType<Paragraph>()];
        paragraphs.ForEach(p => _ = p.ResolvedProperties);
        long bytes = GC.GetAllocatedBytesForCurrentThread();
        paragraphs.ForEach(p => _ = p.ResolvedProperties);
        return GC.GetAllocatedBytesForCurrentThread() - bytes;
    }

    [Fact]
    public void TheListOfAStyleIsTheNearestOnesInItsChain()
    {
        static string Style(string id, string? based, int? list) =>
            $"<w:style w:type=\"paragraph\" w:styleId=\"{id}\">" + (based is null ? string.Empty : $"<w:basedOn w:val=\"{based}\"/>") +
            (list is null ? string.Empty : $"<w:pPr><w:numPr><w:numId w:val=\"{list}\"/></w:numPr></w:pPr>") + "</w:style>";
        using Document doc = TestDocs.Open(
            "<w:p><w:pPr><w:pStyle w:val=\"c\"/></w:pPr></w:p>",
            Style("a", null, 1) + Style("b", "a", 2) + Style("c", "b", null),
            "<w:abstractNum w:abstractNumId=\"0\"/><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"0\"/></w:num>");
        Paragraph paragraph = doc.Body.Blocks().OfType<Paragraph>().Single();
        Assert.Equal(["a", "b", "c"], doc.Styles.Find("c")!.Lineage.Select(s => s.Id));
        Assert.Equal(2, paragraph.Numbering?.NumberingId);

        doc.Styles.Find("b")!.Markup.Node.FirstChild.NextSibling.Remove();

        Assert.Equal(1, paragraph.Numbering?.NumberingId);
    }

    // Styles s0, s1, ... each based on the one before; s0 centres.
    private static string Chain(int count) => string.Concat(Enumerable.Range(0, count).Select(i =>
        $"<w:style w:type=\"paragraph\" w:styleId=\"s{i}\"><w:name w:val=\"s{i}\"/>" +
        (i == 0 ? "<w:pPr><w:jc w:val=\"center\"/></w:pPr>" : $"<w:basedOn w:val=\"s{i - 1}\"/>") + "</w:style>"));
}
