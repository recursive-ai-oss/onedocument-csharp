using System.Text;
using RecursiveAI.OneDocument.Documents.Styles;

namespace RecursiveAI.OneDocument.Documents.Tests;

// What the style sheet is asked for every paragraph and run may not be worked out from the start each time.
public sealed class StyleWorkTests
{
    [Fact]
    public void TheRegionsOfATableStyleAreReadOnce()
    {
        Resolve(8); // loads what is loaded once
        long few = Resolve(8);
        long many = Resolve(4000);
        Assert.True(many < few * 1.3, $"500 times the regions took {(double)many / few:0.0} times the memory traffic.");
    }

    // The memory traffic of formatting 200 cells of a table whose style has the given number of regions, none of which applies.
    private static long Resolve(int regions)
    {
        string style = "<w:style w:type=\"table\" w:styleId=\"T\"><w:name w:val=\"T\"/>" +
            string.Concat(Enumerable.Repeat("<w:tblStylePr w:type=\"nwCell\"><w:rPr><w:b/></w:rPr></w:tblStylePr>", regions)) + "</w:style>";
        var table = new StringBuilder("<w:tbl><w:tblPr><w:tblStyle w:val=\"T\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>");
        table.Insert(table.Length, "<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr>", 200).Append("</w:tbl>");
        using Document doc = TestDocs.Open(table.ToString(), style);
        List<Run> runs = [.. doc.Body.Blocks().OfType<Table>().Single().Rows().SelectMany(r => r.Cells()).SelectMany(c => c.Paragraphs()).SelectMany(p => p.Runs())];
        Assert.Equal(200, runs.Count);
        Assert.Equal(regions, doc.Styles.Find("T")!.TableRegions.Count);
        _ = runs[0].ResolvedProperties;

        long bytes = GC.GetAllocatedBytesForCurrentThread();
        foreach (Run run in runs)
        {
            _ = run.ResolvedProperties;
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
}
