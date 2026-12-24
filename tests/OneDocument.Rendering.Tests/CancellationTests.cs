using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;
using RecursiveAI.OneDocument.Rendering.Spreadsheets;
using RecursiveAI.OneDocument.Spreadsheets;
using RecursiveAI.OneDocument.Spreadsheets.Calc;

namespace RecursiveAI.OneDocument.Rendering.Tests;

public sealed class CancellationTests
{
    [Fact]
    public void CancellingStopsBetweenTheCellsOfAConditionalFormat()
    {
        using var cancel = new CancellationTokenSource();
        int calls = 0;
        FunctionRegistry registry = FunctionRegistry.CreateDefault();
        registry.AddCustom("STOP", 1, 1, args =>
        {
            calls++;
            cancel.Cancel();
            return args[0];
        });
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        for (int i = 1; i <= 200; i++)
        {
            sheet["A" + i].Value = i;
        }

        workbook.Recalculate(new RecalcOptions { Functions = registry });
        sheet.ConditionalFormats.Add(CellRange.Parse("A1:A200"), ConditionalRuleSpec.Expression("STOP(A1)>0", workbook.Styles.AddDifferentialFormat(new DifferentialFormat(new CellFont(Bold: true)))));
        var sheets = new SheetRenderOptions { Fonts = TestFonts.Library };

        Assert.ThrowsAny<OperationCanceledException>(() => WorkbookRenderer.WritePdf(workbook, new MemoryStream(), null, sheets, cancel.Token));

        Assert.Equal(1, calls);
    }
}
