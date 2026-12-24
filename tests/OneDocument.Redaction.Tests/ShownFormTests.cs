using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Text a reader sees that is not stored as the characters of a run.
public class ShownFormTests
{
    private const string T = Attacks.T;
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string WNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Math = "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";

    private static string R(string text, string properties = "") =>
        "<w:r>" + (properties.Length > 0 ? "<w:rPr>" + properties + "</w:rPr>" : string.Empty) + "<w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    private static string P(params string[] content) => "<w:p>" + string.Concat(content) + "</w:p>";

    private static string Sym(string font, string code) => "<w:r><w:sym w:font=\"" + font + "\" w:char=\"" + code + "\"/></w:r>";

    private static (string Written, RedactionReport Report) Redact(byte[] input, RedactionMatch? match = null)
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(match ?? RedactionMatch.Literal(T));
        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        RedactionReport report = file.Redact(plan, output);
        var sb = new StringBuilder();
        using var zip = new ZipArchive(new MemoryStream(output.ToArray()));
        foreach (ZipArchiveEntry entry in zip.Entries)
        {
            using var reader = new StreamReader(entry.Open());
            sb.Append(reader.ReadToEnd());
        }

        return (sb.ToString(), report);
    }

    private static string Why(RedactionReport report) =>
        string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps);

    private static void Removed(byte[] input, string gone, RedactionMatch? match = null)
    {
        (string written, RedactionReport report) = Redact(input, match);
        Assert.True(report.Verified, Why(report));
        Assert.True(report.TotalReplacements > 0, "nothing replaced");
        Assert.DoesNotContain(gone, written, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Arial", "0051")]
    [InlineData("Symbol", "F030")]
    public void ACharacterWrittenAsASymbolIsPartOfTheWord(string font, string code)
    {
        string shown = font == "Arial" ? "Q" : "0";
        string word = shown == "Q" ? "UOKKA4419" : "QUOKKA441";
        byte[] input = Attacks.Docx(shown == "Q" ? P(Sym(font, code), R(word)) : P(R(word), Sym(font, code)));
        Removed(input, "UOKKA", RedactionMatch.Literal(shown == "Q" ? T : word + "0"));
    }

    [Fact]
    public void AnExtendedSymbolIsReadAsItsCharacter()
    {
        byte[] input = Attacks.Docx(P(
            "<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w16se=\"http://schemas.microsoft.com/office/word/2015/wordml/symex\">"
            + "<mc:Choice Requires=\"w16se\"><w16se:symEx w16se:font=\"Arial\" w16se:char=\"0051\"/></mc:Choice><mc:Fallback><w:t>Q</w:t></mc:Fallback></mc:AlternateContent></w:r>",
            R("UOKKA4419")));
        Removed(input, "UOKKA");
    }

    [Fact]
    public void ASymbolOfAnUnknownFontIsNotVerified()
    {
        (_, RedactionReport report) = Redact(Attacks.Docx(P(Sym("Mystery", "F051"), R("UOKKA4419"))));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.unchecked" && g.Location.Contains("document.xml", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("F0FC", "Wingdings")]
    [InlineData("F0B7", "Symbol")]
    [InlineData("F061", "Symbol")]
    public void OrdinarySymbolsStillVerify(string code, string font) =>
        Removed(Attacks.Docx(P(Sym(font, code), R(" " + T))), T);

    [Theory]
    [InlineData("<m:d><m:dPr><m:begChr m:val=\"Q\"/><m:endChr m:val=\"9\"/></m:dPr><m:e><m:r><m:t>UOKKA441</m:t></m:r></m:e></m:d>")]
    [InlineData("<m:d><m:dPr><m:begChr m:val=\"\"/><m:sepChr m:val=\"K\"/><m:endChr m:val=\"\"/></m:dPr><m:e><m:r><m:t>QUOK</m:t></m:r></m:e><m:e><m:r><m:t>A4419</m:t></m:r></m:e></m:d>")]
    [InlineData("<m:nary><m:naryPr><m:chr m:val=\"Q\"/></m:naryPr><m:sub/><m:sup/><m:e><m:r><m:t>UOKKA4419</m:t></m:r></m:e></m:nary>")]
    [InlineData("<m:acc><m:accPr><m:chr m:val=\"9\"/></m:accPr><m:e><m:r><m:t>QUOKKA441</m:t></m:r></m:e></m:acc>")]
    public void TheMarksOfAFormulaArePartOfTheWord(string math)
    {
        byte[] input = Attacks.Docx(P("<m:oMath " + Math + ">" + math + "</m:oMath>"));
        (string written, RedactionReport report) = Redact(input);
        Assert.True(report.Verified, Why(report));
        Assert.True(report.TotalReplacements > 0);
        Assert.DoesNotContain("UOK", written, StringComparison.Ordinal);
        Assert.DoesNotContain("A4419", written, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<w:caps/>")]
    [InlineData("<w:smallCaps/>")]
    public void TextShownInCapitalsIsMatchedAsShownAndAsStored(string caps)
    {
        Removed(Attacks.Docx(P(R("quokka", caps), R("4419"))), "quokka");
        Removed(Attacks.Docx(P(R("quokka4419", caps))), "quokka", RedactionMatch.Literal("quokka4419"));
        Removed(Attacks.Docx(P(R("quokka4419", caps))), "quokka", RedactionMatch.Pattern("QUOKKA[0-9]{4}"));
    }

    [Theory]
    [InlineData("<w:style w:type=\"paragraph\" w:styleId=\"Loud\"><w:rPr><w:caps/></w:rPr></w:style><w:style w:type=\"paragraph\" w:styleId=\"Child\"><w:basedOn w:val=\"Loud\"/></w:style>", "<w:pPr><w:pStyle w:val=\"Child\"/></w:pPr>")]
    [InlineData("<w:style w:type=\"paragraph\" w:styleId=\"Loud\"><w:rPr><w:caps/></w:rPr></w:style><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:basedOn w:val=\"Loud\"/></w:style>", "")]
    public void CapitalsFromAStyleCountToo(string styles, string properties)
    {
        byte[] input = Attacks.Docx("<w:p>" + properties + R("quokka4419") + "</w:p>", b => b
            .Add("/word/styles.xml", Wml + "styles+xml", "<w:styles " + WNs + ">" + styles + "</w:styles>")
            .Rel("/word/document.xml", "rId2", "styles", "styles.xml"));
        Removed(input, "quokka");
    }

    [Fact]
    public void DrawingCapitalsAreMatched()
    {
        byte[] input = Attacks.Mutate(Torture.Pptx(), package =>
        {
            Packaging.IPackagePart part = package.FindPart("/ppt/slides/slide1.xml")!;
            string xml = Encoding.UTF8.GetString(part.GetBytes().Span);
            int at = xml.IndexOf("</p:txBody>", StringComparison.Ordinal);
            part.SetBytes(Encoding.UTF8.GetBytes(xml.Insert(at, "<a:p><a:r><a:rPr cap=\"all\"/><a:t>zebra7</a:t></a:r></a:p>")));
        });
        Removed(input, "zebra", RedactionMatch.Literal("ZEBRA7"));
    }

    [Fact]
    public void AParagraphInsertedWholeAfterADeletedMarkDoesNotKeepItsNeighboursApart()
    {
        const string C = " w:id=\"1\" w:author=\"a\"";
        byte[] input = Attacks.Docx("<w:p><w:pPr><w:rPr><w:del" + C + "/></w:rPr></w:pPr>" + R("QUOK") + "</w:p><w:ins" + C + ">" + P(R("zz")) + "</w:ins>" + P(R("KA4419")));
        Removed(input, "KA4419");
    }

    [Theory]
    [InlineData("QUOKKA", "decimal", 1, "nothing", "4419")]
    [InlineData("%1", "decimal", 441, "nothing", "9 and more")]
    public void AListLabelReadsOnIntoItsParagraph(string level, string format, int start, string suffix, string text)
    {
        byte[] input = Numbered(level, format, start, suffix, text);
        RedactionMatch match = RedactionMatch.Literal(level == "%1" ? "4419 and" : T);
        (string written, RedactionReport report) = Redact(input, match);
        Assert.True(report.Verified, Why(report));
        Assert.True(report.TotalReplacements > 0);
        Assert.DoesNotContain(">" + text + "<", written, StringComparison.Ordinal);
    }

    [Fact]
    public void ALabelThatSpellsTheMatchByItselfIsNotVerified()
    {
        (_, RedactionReport report) = Redact(Numbered("441%1", "decimal", 9, "tab", "text"), RedactionMatch.Literal("4419"));
        Assert.False(report.Verified);
    }

    [Fact]
    public void AnOrdinaryNumberedDocumentVerifies()
    {
        byte[] input = Numbered("Article %1.", "decimal", 1, "tab", "The code is " + T + ".");
        Removed(input, T);
        Removed(input, T, RedactionMatch.Pattern("QUOKKA[0-9]{4}"));
        Removed(Numbered("%1.", "decimal", 1, "space", T), T, RedactionMatch.Pattern("^QUOKKA[0-9]{4}$"));
    }

    [Theory]
    [InlineData("<tspan>QUOK</tspan></text><text><tspan>KA4419</tspan>")]
    [InlineData("QUOK</text>\n  <g><text>KA4419</text></g><text>")]
    [InlineData("Jane</text><text>Quokka")]
    public void AWordSplitOverTextElementsOfADrawingIsNotVerified(string content)
    {
        byte[] input = Picture(content);
        (_, RedactionReport report) = Redact(input, RedactionMatch.Literal(content.StartsWith("Jane", StringComparison.Ordinal) ? "Jane Quokka" : T));
        Assert.False(report.Verified, Why(report));
        Assert.Contains(report.Survivors, static s => s.Location.Contains("image1.svg", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("<style>.a{display:none}</style><text><tspan>QUOK</tspan><tspan class=\"a\">zz</tspan><tspan>KA4419</tspan></text>")]
    [InlineData("<text><tspan>QUOK</tspan><tspan style=\"opacity:0\">zz</tspan><tspan>KA4419</tspan></text>")]
    [InlineData("<text style=\"text-transform:uppercase\">quokka4419</text>")]
    public void DrawingTextHiddenOrCasedByStyleIsReadEachWay(string svg)
    {
        (string written, RedactionReport report) = Redact(Picture(svg, wrapped: false));
        Assert.True(report.Verified, Why(report));
        Assert.True(report.TotalReplacements > 0, "nothing replaced");
        Assert.DoesNotContain("KA4419", written, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void TextOfAnUnknownKindOfXmlIsReadAcrossElements()
    {
        const string Word2003 = "<w:wordDocument xmlns:w=\"http://schemas.microsoft.com/office/word/2003/wordml\"><w:body><w:p><w:r><w:t>QUOK</w:t></w:r><w:r><w:t>KA4419</w:t></w:r></w:p></w:body></w:wordDocument>";
        byte[] input = Attacks.Docx(P(R("x")), b => b.Add("/word/chunk.xml", "application/xml", Word2003).Rel("/word/document.xml", "rId2", "aFChunk", "chunk.xml"));
        (_, RedactionReport report) = Redact(input);
        Assert.False(report.Verified, Why(report));
    }

    [Fact]
    public void AnEmbeddedFileThatCannotBeOpenedIsNotVerified()
    {
        var inner = new MemoryStream();
        using (var zip = new ZipArchive(inner, ZipArchiveMode.Create, true))
        {
            using var writer = new StreamWriter(zip.CreateEntry("content.xml").Open());
            writer.Write("<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\"><p><span>nothing</span></p></office:document-content>");
        }

        byte[] input = Attacks.Docx(P(R("x")), b => b.AddBytes("/word/embeddings/inner.odt", "application/vnd.oasis.opendocument.text", inner.ToArray())
            .Rel("/word/document.xml", "rId2", "package", "embeddings/inner.odt"));
        (_, RedactionReport report) = Redact(input);
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Location.Contains("inner.odt", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("lowerLetter")]
    [InlineData("upperRoman")]
    public void AHugeListStartMakesNoHugeLabel(string format)
    {
        long before = GC.GetAllocatedBytesForCurrentThread();
        Redact(Numbered("%1", format, 2_000_000_000, "tab", "secret"));
        Assert.True(GC.GetAllocatedBytesForCurrentThread() - before < 100_000_000);
    }

    private static byte[] Picture(string content, bool wrapped = true) => Attacks.Docx(P(R("x")), b => b
        .Add("/word/media/image1.svg", "image/svg+xml", "<svg xmlns=\"http://www.w3.org/2000/svg\">" + (wrapped ? "<text>" + content + "</text>" : content) + "</svg>")
        .Rel("/word/document.xml", "rId2", "image", "media/image1.svg"));

    private static byte[] Numbered(string level, string format, int start, string suffix, string text) => Attacks.Docx(
        "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" + R(text) + "</w:p>",
        b => b.Add("/word/numbering.xml", Wml + "numbering+xml", "<w:numbering " + WNs + "><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"" + start
            + "\"/><w:numFmt w:val=\"" + format + "\"/><w:suff w:val=\"" + suffix + "\"/><w:lvlText w:val=\"" + level + "\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>")
            .Rel("/word/document.xml", "rId3", "numbering", "numbering.xml"));
}
