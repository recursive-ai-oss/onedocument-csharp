using OneRender.Painting;
using OneRender.Pdf;
using RecursiveAI.OneDocument.Rendering.Spreadsheets;
using RecursiveAI.OneDocument.Spreadsheets;
using RecursiveAI.OneDocument.Tools.ChartProbe;

namespace RecursiveAI.OneDocument.Rendering.Tests;

// What a laid-out workbook remembers while it is painted is shared by its pages: it must not change what a later output holds,
// and pages may be painted from several threads.
public sealed class SheetPaintingAgainTests
{
    private static Workbook Open()
    {
        var sheets = new List<TestXlsx.Sheet>();
        for (int s = 0; s < 2; s++)
        {
            var sheet = new TestXlsx.Sheet("S" + s)
            {
                Cols = "<cols><col min=\"1\" max=\"5\" width=\"25\" customWidth=\"1\"/></cols>",
                Drawing = "rId1",
                DrawingXml = "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    string.Concat(Enumerable.Range(0, 12).Select(i =>
                        $"<xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{(i * 20) + 5}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=\"1500000\" cy=\"900000\"/><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{i + 40}\" name=\"c{i}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rIdC\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>")) +
                    string.Concat(Enumerable.Range(0, 12).Select(i =>
                        $"<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{i * 20}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=\"300000\" cy=\"300000\"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{i + 2}\" name=\"p{i}\"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"rIdI\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst=\"rect\"/></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>")) +
                    "</xdr:wsDr>",
                DrawingRels = "<Relationship Id=\"rIdI\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image1.png\"/><Relationship Id=\"rIdC\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"/>",
                Conditional = "<conditionalFormatting sqref=\"D1:D240\"><cfRule type=\"expression\" priority=\"1\" dxfId=\"0\"><formula>MOD(SUM($D$1:D1),3)=0</formula></cfRule></conditionalFormatting>",
            };
            sheet.Parts.Add(("xl/media/image1.png", "image/png", DrawingSamples.Png()));
            sheet.Parts.Add(("xl/charts/chart1.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
                System.Text.Encoding.UTF8.GetBytes(ChartSamples.All().First(c => c.Name == "line").Xml)));
            for (int r = 1; r <= 240; r++)
            {
                string text = string.Concat(Enumerable.Repeat("shared words of a long text ", 4)) + (r % 7);
                sheet.Set("A" + r, text, TestXlsx.Justify);
                sheet.Set("B" + r, "<si><r><rPr><b/></rPr><t>" + new string('r', 70) + (r % 5) + "</t></r><r><t> plain</t></r></si>");
                sheet.Set("C" + r, text);
                sheet.Set("D" + r, (r * 7) % 100);
                sheet.Set("E" + r, (r * 1234.567) + s, TestXlsx.Money);
                sheet.RowAttributes[r] = " ht=\"45\" customHeight=\"1\"";
            }

            sheets.Add(sheet);
        }

        return Workbook.Open(new MemoryStream(TestXlsx.Build(sheets)));
    }

    private static SheetLayoutDocument Layout(Workbook workbook) =>
        WorkbookRenderer.Layout(workbook, new SheetRenderOptions { Fonts = TestFonts.Library });

    private static byte[] Pdf(SheetLayoutDocument layout)
    {
        using var pdf = new MemoryStream();
        WorkbookRenderer.WritePdf(layout, pdf);
        return pdf.ToArray();
    }

    private static byte[] Page(SheetLayoutDocument layout, DisplayList list)
    {
        using var pdf = new MemoryStream();
        using (var writer = new DisplayListPdfWriter(pdf, new PdfOutputOptions { Title = "page", Language = "en-US", Tagged = true, LeaveOpen = true }, layout.Context.Images))
        {
            writer.AddPage(list, new PdfPageSetup(2000, 2000));
            writer.Finish();
        }

        return pdf.ToArray();
    }

    [Fact]
    public void ASecondOutputOfOneLayoutIsTheSameAsTheFirst()
    {
        using Workbook workbook = Open();
        SheetLayoutDocument layout = Layout(workbook);
        byte[] first = Pdf(layout);
        Assert.Equal(first, Pdf(layout));
        Assert.Equal(first, Pdf(Layout(workbook)));
    }

    [Fact]
    public void PagesPaintedFromSeveralThreadsAreTheSame()
    {
        using Workbook workbook = Open();
        SheetLayoutDocument serial = Layout(workbook);
        byte[][] expected = [.. serial.Pages.Select(p => Page(serial, WorkbookRenderer.Paint(serial, p)))];
        Assert.True(expected.Length > 4);
        for (int round = 0; round < 6; round++)
        {
            SheetLayoutDocument layout = Layout(workbook);
            var lists = new DisplayList[layout.Pages.Count * 4];
            Parallel.For(0, lists.Length, new ParallelOptions { MaxDegreeOfParallelism = 8 },
                i => lists[i] = WorkbookRenderer.Paint(layout, layout.Pages[i % layout.Pages.Count]));
            for (int i = 0; i < lists.Length; i++)
            {
                Assert.Equal(expected[i % expected.Length], Page(layout, lists[i]));
            }
        }
    }
}
