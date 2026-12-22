using System.Runtime.CompilerServices;
using RecursiveAI.OneDocument.IO;

namespace RecursiveAI.OneDocument.Presentations.Tests;

/// <summary>A presentation that needed a password is written without one, and the export loss report says so.</summary>
public sealed class SavePasswordLossTests
{
    private const string Code = "loss.password-protection";

    private static string Data(string name, [CallerFilePath] string here = "") =>
        Path.GetFullPath(Path.Combine(Path.GetDirectoryName(here)!, "../../testdata", name));

    private static Presentation Secret(string kind)
    {
        var context = new OpenContext(password: "secret");
        if (kind == "pptx")
        {
            return Presentation.Open(Data("encryption/secret-runs.pptx"), context);
        }

        byte[] encrypted = PptEncryptor.Encrypt(File.ReadAllBytes(Data("ppt/lo-slide-runs.ppt")), "secret");
        return Presentation.Open(ByteSource.FromMemory(encrypted), context);
    }

    [Theory]
    [InlineData("pptx", OfficeFormat.Pptx)]
    [InlineData("pptx", OfficeFormat.Odp)]
    [InlineData("pptx", OfficeFormat.Html)]
    [InlineData("pptx", OfficeFormat.Markdown)]
    [InlineData("ppt", OfficeFormat.Pptx)]
    [InlineData("ppt", OfficeFormat.Odp)]
    public void SaveToAStreamReportsTheLostPassword(string source, OfficeFormat format)
    {
        using Presentation deck = Secret(source);
        using var output = new MemoryStream();
        deck.SaveAs(output, format);
        deck.SaveAs(Stream.Null, format);
        Assert.Equal(1, deck.ExportLoss?.CountOf(Code));
        if (format is not (OfficeFormat.Html or OfficeFormat.Markdown))
        {
            using OfficeFile reopened = Office.Open(ByteSource.FromMemory(output.ToArray()));
        }

        Assert.Throws<InvalidOperationException>(() => deck.Save());
    }

    [Fact]
    public void SaveToAPathReportsIt()
    {
        using Presentation deck = Secret("pptx");
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try
        {
            deck.SaveAs(path);
            Assert.Equal(1, deck.ExportLoss?.CountOf(Code));
            using Presentation reopened = Presentation.Open(path);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void UnprotectedAndDefaultPasswordSourcesHaveNoEntry()
    {
        using Presentation plain = Presentation.Open(Data("encryption/plain-runs.pptx"), new OpenContext(password: "secret"));
        plain.SaveAs(Stream.Null, OfficeFormat.Pptx);
        Assert.Null(plain.ExportLoss);

        byte[] encrypted = PptEncryptor.Encrypt(File.ReadAllBytes(Data("ppt/lo-slide-runs.ppt")), "/01Hannes Ruescher/01");
        using Presentation readOnly = Presentation.Open(ByteSource.FromMemory(encrypted));
        readOnly.SaveAs(Stream.Null, OfficeFormat.Pptx);
        Assert.Null(readOnly.ExportLoss);
    }
}
