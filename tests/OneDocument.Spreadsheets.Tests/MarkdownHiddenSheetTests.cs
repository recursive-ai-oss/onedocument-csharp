namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

public sealed class MarkdownHiddenSheetTests
{
    [Fact]
    public void Hidden_and_very_hidden_sheets_are_not_written()
    {
        using Workbook book = Workbook.Create();
        book.Sheets[0]["A1"].SetString("shown");
        Worksheet hidden = book.Sheets.Add("Quiet");
        hidden["A1"].SetString("first secret");
        hidden.State = SheetState.Hidden;
        Worksheet veryHidden = book.Sheets.Add("Quieter");
        veryHidden["A1"].SetString("second secret");
        veryHidden.State = SheetState.VeryHidden;

        using var ms = new MemoryStream();
        book.SaveAs(ms, OfficeFormat.Markdown);
        foreach (string md in new[] { book.ToMarkdown(), System.Text.Encoding.UTF8.GetString(ms.ToArray()) })
        {
            Assert.Contains("shown", md, StringComparison.Ordinal);
            Assert.DoesNotContain("Quiet", md, StringComparison.Ordinal);
            Assert.DoesNotContain("secret", md, StringComparison.Ordinal);
        }

        book.ToMarkdown();
        Assert.Equal(2, book.ExportLoss!.CountOf("loss.hidden-sheets"));
        Assert.Equal("Hidden sheets are not written.", book.ExportLoss.Items.Single(i => i.Code == "loss.hidden-sheets").Message);
    }
}
