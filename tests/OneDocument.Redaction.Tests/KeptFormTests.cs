using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Presentations;

namespace RecursiveAI.OneDocument.Redaction.Tests;

/// <summary>Where a font or a setting shows other characters than are stored, what a match leaves keeps its stored form.</summary>
public sealed class KeptFormTests
{
    static KeptFormTests()
    {
        DocumentFormats.Register(FormatRegistry.Default);
        PresentationFormats.Register(FormatRegistry.Default);
    }

    private const string Symbol = "<w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"/>";

    private static string Redacted(string paragraph, string term)
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal(term));
        using var output = new MemoryStream();
        using Document doc = Document.Open(new MemoryStream(Attacks.Docx("<w:p>" + paragraph + "</w:p>")));
        RedactionReport report = doc.Redact(plan, output);
        Assert.True(report.Verified, string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors));
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(output.ToArray()));
        using var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static string Run(string text, string properties) => "<w:r><w:rPr>" + properties + "</w:rPr><w:t>" + text + "</w:t></w:r>";

    // With nothing hidden or tracked, and with a run in capitals that sends the paragraph through every reading.
    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:rPr><w:caps/></w:rPr><w:t>x</w:t></w:r>")]
    public void LettersOfTheSymbolFontThatStayAreStoredAsBefore(string other)
    {
        string xml = Redacted(Run("abgde", Symbol) + other, "\u03B2\u03B3");
        Assert.Contains(">a\u2588\u2588de</w:t>", xml, StringComparison.Ordinal);
    }

    [Fact]
    public void CharactersStoredInTheSymbolFontsOwnRangeStay()
    {
        string xml = Redacted(Run("\uF061\uF062\uF0D6", Symbol), "\u03B2");
        Assert.Contains(">\uF061\u2588\uF0D6</w:t>", xml.Replace("&#xF061;", "\uF061", StringComparison.Ordinal).Replace("&#xF0D6;", "\uF0D6", StringComparison.Ordinal), StringComparison.Ordinal);
    }

    [Fact]
    public void ASymbolElementBesideAMatchStaysAsItWas()
    {
        const string Sym = "<w:sym w:font=\"Symbol\" w:char=\"F061\"/>";
        string xml = Redacted("<w:r>" + Sym + "<w:t>Roebuck</w:t></w:r>", "Roebuck");
        Assert.Contains(Sym, xml, StringComparison.Ordinal);
    }

    [Fact]
    public void TextShownInCapitalsKeepsItsStoredCase()
    {
        string xml = Redacted(Run("Jane Roebuck stays", "<w:caps/>"), "ROEBUCK");
        Assert.Contains(">Jane \u2588\u2588\u2588\u2588\u2588\u2588\u2588 stays</w:t>", xml, StringComparison.Ordinal);
    }

    [Fact]
    public void LettersOfASlideRunInTheSymbolFontStayAsStored()
    {
        byte[] input = Attacks.Mutate(Torture.Pptx(), pkg =>
        {
            RecursiveAI.OneDocument.Packaging.IPackagePart slide = pkg.FindPart("/ppt/slides/slide1.xml")!;
            string xml = Encoding.UTF8.GetString(slide.GetBytes().Span);
            int at = xml.IndexOf("</a:p>", StringComparison.Ordinal);
            slide.SetBytes(Encoding.UTF8.GetBytes(xml.Insert(at, "<a:r><a:rPr><a:latin typeface=\"Symbol\"/></a:rPr><a:t>abgde</a:t></a:r>")));
        });
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("\u03B2\u03B3"));
        using var output = new MemoryStream();
        using Presentation p = Presentation.Open(new MemoryStream(input));
        p.Redact(plan, output);
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(output.ToArray()));
        using var reader = new StreamReader(zip.GetEntry("ppt/slides/slide1.xml")!.Open(), Encoding.UTF8);
        Assert.Contains(">a\u2588\u2588de</a:t>", reader.ReadToEnd(), StringComparison.Ordinal);
    }
}
