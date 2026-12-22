using System.Runtime.CompilerServices;
using RecursiveAI.OneDocument.IO;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>A workbook that needed a password is written without one, and the export loss report says so.</summary>
public sealed class SavePasswordLossTests
{
    private const string Code = "loss.password-protection";

    private static string Data(string name, [CallerFilePath] string here = "") =>
        Path.GetFullPath(Path.Combine(Path.GetDirectoryName(here)!, "../../testdata/encryption", name));

    private static Workbook Secret(string name) => Workbook.Open(Data(name), new OpenContext(password: "secret"));

    public static TheoryData<string, OfficeFormat> Ways()
    {
        var data = new TheoryData<string, OfficeFormat>();
        foreach (string source in new[] { "secret-basic.xlsx", "secret-basic.xls" })
        {
            foreach (OfficeFormat format in new[] { OfficeFormat.Xlsx, OfficeFormat.Xlsb, OfficeFormat.Xls, OfficeFormat.Ods, OfficeFormat.Csv, OfficeFormat.Html, OfficeFormat.Markdown })
            {
                data.Add(source, format);
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(Ways))]
    public void SaveToAStreamReportsTheLostPassword(string source, OfficeFormat format)
    {
        using Workbook book = Secret(source);
        using var output = new MemoryStream();
        book.SaveAs(output, format);
        book.SaveAs(Stream.Null, format);
        Assert.Equal(1, book.ExportLoss?.CountOf(Code));
        if (format is not (OfficeFormat.Csv or OfficeFormat.Html or OfficeFormat.Markdown))
        {
            // Opening without a password proves the output is not encrypted.
            using OfficeFile reopened = Office.Open(ByteSource.FromMemory(output.ToArray()));
        }

        Assert.Throws<InvalidOperationException>(() => book.Save());
    }

    [Theory]
    [InlineData("secret-basic.xlsx")]
    [InlineData("secret-basic.xls")]
    public void SaveToAPathAndTheDirectExportsReportIt(string source)
    {
        using Workbook book = Secret(source);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            book.SaveAs(path);
            Assert.Equal(1, book.ExportLoss?.CountOf(Code));
            using Workbook reopened = Workbook.Open(path);
        }
        finally
        {
            File.Delete(path);
        }

        book.ToHtml();
        Assert.Equal(1, book.ExportLoss?.CountOf(Code));
        book.ToMarkdown();
        Assert.Equal(1, book.ExportLoss?.CountOf(Code));
    }

    [Theory]
    [InlineData("secret-basic.xlsx")]
    [InlineData("secret-basic.xls")]
    public void AnOutputSavedWithAPasswordHasNoEntry(string source)
    {
        using Workbook book = Secret(source);
        book.SaveAs(Stream.Null, OfficeFormat.Xlsx);
        book.SaveAs(Stream.Null, OfficeFormat.Xls, "other");
        Assert.Equal(0, book.ExportLoss?.CountOf(Code));
    }

    [Fact]
    public void TheCsvWriterReportsItToTheCallersSink()
    {
        using Workbook book = Secret("secret-basic.xlsx");
        var loss = new Diagnostics.LossReport();
        Csv.CsvDocument.Write(book, Stream.Null, loss: loss);
        Assert.Equal(1, loss.CountOf(Code));
    }

    [Fact]
    public void UnprotectedAndDefaultPasswordSourcesHaveNoEntry()
    {
        using Workbook plain = Workbook.Open(Data("plain-basic.xlsx"), new OpenContext(password: "secret"));
        plain.ToMarkdown();
        Assert.Equal(0, plain.ExportLoss?.CountOf(Code));
        plain.SaveAs(Stream.Null, OfficeFormat.Xlsx);
        Assert.Null(plain.ExportLoss);

        using var xls = new MemoryStream();
        plain.SaveAs(xls, OfficeFormat.Xls, "VelvetSweatshop");
        foreach (Workbook book in new[] { Workbook.Open(Data("velvet-epplus.xlsx")), Workbook.Open(new MemoryStream(xls.ToArray())) })
        {
            using (book)
            {
                book.SaveAs(Stream.Null, OfficeFormat.Xlsx);
                Assert.Null(book.ExportLoss);
            }
        }
    }
}
