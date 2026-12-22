using System.Runtime.CompilerServices;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.IO;

namespace RecursiveAI.OneDocument.Documents.Tests;

/// <summary>A document that needed a password is written without one, and the export loss report says so.</summary>
public sealed class SavePasswordLossTests
{
    private const string Code = "loss.password-protection";

    static SavePasswordLossTests() => DocumentFormats.Register(FormatRegistry.Default);

    private static string Data(string name, [CallerFilePath] string here = "") =>
        Path.GetFullPath(Path.Combine(Path.GetDirectoryName(here)!, "../../testdata", name));

    private static Document Secret(string name) => Document.Open(Data("encryption/" + name), new OpenContext(password: "secret"));

    private static void AssertReported(Document doc, byte[] output)
    {
        Assert.Equal(1, doc.ExportLoss?.CountOf(Code));
        // Opening without a password proves the output is not encrypted.
        using OfficeFile reopened = Office.Open(ByteSource.FromMemory(output));
    }

    public static TheoryData<string, OfficeFormat> Ways()
    {
        var data = new TheoryData<string, OfficeFormat>();
        foreach (string source in new[] { "secret-basic.docx", "secret-basic.doc" })
        {
            foreach (OfficeFormat format in new[] { OfficeFormat.Docx, OfficeFormat.FlatOpcDocument, OfficeFormat.Rtf, OfficeFormat.Odt, OfficeFormat.Html })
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
        using Document doc = Secret(source);
        using var first = new MemoryStream();
        doc.SaveAs(first, format);
        AssertReported(doc, first.ToArray());

        // Each save has its own report: the count does not build up.
        using var second = new MemoryStream();
        doc.SaveAs(second, format);
        AssertReported(doc, second.ToArray());
    }

    [Theory]
    [InlineData("secret-basic.docx")]
    [InlineData("secret-basic.doc")]
    public void SaveToAPathAndTheMarkdownExportsReportIt(string source)
    {
        using Document doc = Secret(source);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try
        {
            doc.SaveAs(path);
            AssertReported(doc, File.ReadAllBytes(path));
        }
        finally
        {
            File.Delete(path);
        }

        doc.ToMarkdown();
        Assert.Equal(1, doc.ExportLoss?.CountOf(Code));
        doc.ToHtml();
        Assert.Equal(1, doc.ExportLoss?.CountOf(Code));
        using var markdown = new MemoryStream();
        doc.SaveAs(markdown, OfficeFormat.Markdown);
        Assert.Equal(1, doc.ExportLoss?.CountOf(Code));
        Assert.Throws<InvalidOperationException>(() => doc.Save());
    }

    [Fact]
    public void AnUnprotectedSourceHasNoEntryAndKeepsNoEarlierReport()
    {
        using Document doc = Document.Open(Data("encryption/plain-basic.docx"), new OpenContext(password: "secret"));
        doc.ToMarkdown();
        Assert.Equal(0, doc.ExportLoss?.CountOf(Code));
        using var output = new MemoryStream();
        doc.SaveAs(output, OfficeFormat.Docx);
        Assert.Null(doc.ExportLoss);
    }

    [Fact]
    public void SaveDropsTheReportOfAnEarlierExport()
    {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        File.Copy(Data("encryption/plain-basic.docx"), path);
        try
        {
            using Document doc = Document.Open(path);
            doc.ToMarkdown();
            doc.Save();
            Assert.Null(doc.ExportLoss);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void AWordBinaryFileNeedsItsPasswordEvenWhenItIsTheSpreadsheetDefault()
    {
        byte[] encrypted = DocEncryptor.CryptoApi(File.ReadAllBytes(Data("doc/basic.doc")), "VelvetSweatshop");
        using Document doc = Document.Open(ByteSource.FromMemory(encrypted), new OpenContext(password: "VelvetSweatshop"));
        using var output = new MemoryStream();
        doc.SaveAs(output, OfficeFormat.Docx);
        AssertReported(doc, output.ToArray());
    }
}
