using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Cli.Tests;

public sealed class OutputSafetyTests : IDisposable
{
    private readonly string _dir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR") ?? Path.GetTempPath(), "cli-safety-" + Guid.NewGuid().ToString("N")[..8]);

    public OutputSafetyTests() => Directory.CreateDirectory(_dir);

    public void Dispose() => Directory.Delete(_dir, true);

    private string At(string name) => Path.Combine(_dir, name);

    private string Docx(string name = "a.docx", int paragraphs = 3)
    {
        using Document doc = Document.Create();
        for (int i = 1; i <= paragraphs; i++)
        {
            doc.Body.AddParagraph("Paragraph " + i.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        doc.SaveAs(At(name));
        return At(name);
    }

    private string Book(string name = "b.xlsx")
    {
        using Workbook book = Workbook.Create();
        book.Sheets[0]["A1"].Value = 7;
        book.SaveAs(At(name));
        return At(name);
    }

    private string Deck()
    {
        using Presentation deck = Presentation.Create();
        deck.AddSlide("Blank");
        deck.AddSlide("Blank");
        deck.SaveAs(At("p.pptx"));
        return At("p.pptx");
    }

    private static (int Code, string Error) Run(params string[] args)
    {
        var error = new StringWriter();
        int code = Program.Invoke(args, error);
        return (code, error.ToString());
    }

    private static void Refused(string input, params string[] args)
    {
        byte[] before = File.ReadAllBytes(input);
        (int code, string error) = Run(args);
        Assert.True(code == 2, $"exit {code} for {string.Join(' ', args)}: {error}");
        Assert.StartsWith("error: ", error, StringComparison.Ordinal);
        Assert.Equal(before, File.ReadAllBytes(input));
    }

    [Fact]
    public void Extract_never_writes_over_its_input()
    {
        string input = Docx();
        Refused(input, "extract", input, "-o", input);
        Refused(input, "extract", input, "-o", input, "--json");
        Refused(input, "extract", input, "-o", Path.GetRelativePath(Environment.CurrentDirectory, input));

        Directory.CreateDirectory(At("sub"));
        Refused(input, "extract", input, "-o", Path.Combine(At("sub"), "..", "a.docx"));

        File.CreateSymbolicLink(At("link.txt"), "a.docx");
        Refused(input, "extract", input, "-o", At("link.txt"));
        Refused(input, "extract", At("link.txt"), "-o", input);

        Directory.CreateSymbolicLink(At("alias"), _dir);
        Refused(input, "extract", input, "-o", Path.Combine(At("alias"), "a.docx"));

        // Another letter case names the same file only where the file system ignores case.
        string upper = At("A.DOCX");
        if (File.Exists(upper))
        {
            Refused(input, "extract", input, "-o", upper);
        }
        else
        {
            Assert.Equal(0, Run("extract", input, "-o", upper).Code);
        }

        Assert.Equal(0, Run("extract", input, "-o", At("a.txt")).Code);
    }

    [Fact]
    public void Another_format_never_replaces_the_input_and_the_same_format_may()
    {
        string doc = Docx();
        File.CreateSymbolicLink(At("doc.pdf"), "a.docx");
        Refused(doc, "convert", doc, At("doc.pdf"));
        Refused(doc, "render", doc, "-o", At("doc.pdf"));
        Refused(doc, "convert", doc, doc);
        Assert.Equal(0, Run("sanitize", doc, doc).Code);

        // A document under a misleading name is still a document.
        string named = At("named.pdf");
        File.Copy(doc, named);
        Refused(named, "render", named, "-o", named);
        Refused(named, "convert", named, named);

        string rtf = At("r.rtf");
        Assert.Equal(0, Run("convert", doc, rtf).Code);
        Refused(rtf, "sanitize", rtf, rtf);

        string book = Book();
        File.CreateSymbolicLink(At("b.csv"), "b.xlsx");
        Refused(book, "recalc", book, "-o", At("b.csv"));
        Assert.Equal(0, Run("recalc", book, "-o", book).Code);
        string csv = At("c.csv");
        File.WriteAllText(csv, "a,b\n1,2\n");
        Assert.Equal(0, Run("recalc", csv, "-o", csv).Code);

        string template = Docx("t.docx");
        string data = At("d.json");
        File.WriteAllText(data, "{}");
        Refused(template, "template", template, data, "-o", template);
        File.CreateSymbolicLink(At("d.docx"), "d.json");
        Refused(data, "template", template, data, "-o", At("d.docx"));
    }

    [Theory]
    [InlineData("w.xlsx")]
    [InlineData("w.xlsm")]
    [InlineData("w.xlsb")]
    [InlineData("w.xls")]
    [InlineData("w.csv")]
    public void Recalc_writes_a_workbook_back_to_its_own_file(string name)
    {
        string book = Book(name);
        if (name == "w.csv")
        {
            // Delimited text is recognised from its content, which a single value does not show.
            File.WriteAllText(book, "7,2\n3,4\n");
        }

        (int code, string error) = Run("recalc", book, "-o", book);
        Assert.True(code == 0, error);

        // Without an output only the OOXML and binary workbooks have a file to save to.
        if (name is not ("w.xls" or "w.csv"))
        {
            (code, error) = Run("recalc", book);
            Assert.True(code == 0, error);
        }

        using Workbook saved = Workbook.Open(book);
        Assert.Equal(7, saved.Sheets[0]["A1"].Number);
    }

    [Fact]
    public void A_pdf_is_not_written_when_only_some_pages_are_asked_for()
    {
        foreach (string input in new[] { Docx(paragraphs: 120), Book(), Deck() })
        {
            string output = At("out.pdf");
            File.WriteAllText(output, "old");
            (int code, string error) = Run("render", input, "-o", output, "--pages", "1");
            Assert.Equal(2, code);
            Assert.Contains("--pages", error, StringComparison.Ordinal);
            Assert.Equal("old", File.ReadAllText(output));
            Assert.Equal(0, Run("render", input, "-o", output, "--pages", "all").Code);
            Assert.StartsWith("%PDF", File.ReadAllText(output, Encoding.Latin1), StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData("out.pdf", "--profile x4")]
    [InlineData("out.pdf", "--dpi 96")]
    [InlineData("out.pdf", "--width 100")]
    [InlineData("out.pdf", "--quality 50")]
    [InlineData("out.pdf", "--transparent")]
    [InlineData("out.pdf", "--svg-glyphs text")]
    [InlineData("out.pdf", "--profile ua --no-tags")]
    [InlineData("out.pdf", "--pages x")]
    [InlineData("out.png", "--quality 50")]
    [InlineData("out.png", "--profile ua")]
    [InlineData("out.png", "--no-tags")]
    [InlineData("out.jpg", "--transparent")]
    [InlineData("out.png", "--dpi 96 --width 100")]
    [InlineData("out.png", "--dpi 5000")]
    [InlineData("out.png", "--page 1 --pages 2")]
    [InlineData("out.png", "-o other.png")]
    public void An_option_that_would_be_ignored_is_a_usage_error(string output, string options)
    {
        (int code, _) = Run(["render", Docx(), "-o", At(output), .. options.Split(' ')]);
        Assert.Equal(2, code);
        Assert.False(File.Exists(At(output)));
    }

    [Fact]
    public void Other_commands_refuse_options_they_would_ignore()
    {
        string doc = Docx();
        string book = Book();
        Assert.Equal(2, Run("template", "--validate", doc, "-o", At("x.docx")).Code);
        Assert.Equal(2, Run("template", "--validate", "--strict", doc).Code);
        Assert.Equal(2, Run("recalc", book, "--threads", "-1").Code);
        Assert.Equal(2, Run("extract", doc, "-o", At("1.txt"), "-o", At("2.txt")).Code);
        Assert.Equal(2, Run("inspect", doc, "--password", "a", "--password", "b").Code);
    }

    [Fact]
    public void Ordinary_mistakes_are_one_line_and_an_exit_code()
    {
        string doc = Docx();
        string book = Book();
        string absent = At("absent.docx");
        string nowhere = Path.Combine(At("no"), "such", "out.pdf");
        Directory.CreateDirectory(At("taken.pdf"));
        string data = At("d.json");
        File.WriteAllText(data, "{}");
        (int Code, string[] Args)[] cases =
        [
            (1, ["convert", absent, At("o.pdf")]),
            (1, ["render", absent, "-o", At("o.pdf")]),
            (2, ["convert", doc, At("o.zzz")]),
            (2, ["recalc", book, "-o", At("o.zzz")]),
            (2, ["template", doc, data, "-o", At("o.zzz")]),
            (1, ["convert", doc, nowhere]),
            (1, ["render", doc, "-o", nowhere]),
            (1, ["extract", doc, "-o", nowhere]),
            (1, ["recalc", book, "-o", nowhere]),
            (1, ["sanitize", doc, nowhere]),
            (1, ["template", doc, data, "-o", nowhere]),
            (1, ["convert", doc, At("taken.pdf")]),
            (1, ["render", doc, "-o", At("taken.pdf")]),
        ];
        foreach ((int expected, string[] args) in cases)
        {
            (int code, string error) = Run(args);
            Assert.True(code == expected, $"exit {code}, not {expected}, for {string.Join(' ', args)}: {error}");
            Assert.StartsWith("error", error, StringComparison.Ordinal);
            Assert.DoesNotContain("   at ", error, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void A_missing_font_directory_is_warned_about()
    {
        (int code, string error) = Run("render", Docx(), "-o", At("o.pdf"), "--font-dir", At("no-fonts"));
        Assert.Equal(0, code);
        Assert.Contains("warning: the font directory", error, StringComparison.Ordinal);
    }

    [Fact]
    public void A_failed_multi_page_export_leaves_the_files_already_there()
    {
        string doc = Docx(paragraphs: 220);
        File.WriteAllText(At("c-1.png"), "old");
        Directory.CreateDirectory(At("c-2.png"));
        (int code, _) = Run("render", doc, "-o", At("c.png"), "--pages", "1-2", "--dpi", "24");
        Assert.Equal(1, code);
        Assert.Equal("old", File.ReadAllText(At("c-1.png")));
        Assert.Empty(Directory.GetFiles(_dir, "*.tmp", new EnumerationOptions { AttributesToSkip = 0 }));
    }
}
