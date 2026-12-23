using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Each view of a document has its own formatting and its own reader of alternate content; a pattern is tried over those views also when
// there are too many mixtures to write out.
public class ShownStateTests
{
    private const string T = Attacks.T;
    private const string Pattern = "QUOKKA[0-9]{4}";
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string WNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Change = " w:id=\"1\" w:author=\"a\"";

    private const string Styles =
        "<w:style w:type=\"character\" w:styleId=\"Secretive\"><w:rPr><w:vanish/></w:rPr></w:style>"
        + "<w:style w:type=\"paragraph\" w:styleId=\"Quiet\"><w:rPr><w:vanish/></w:rPr></w:style>"
        + "<w:style w:type=\"character\" w:styleId=\"Loud\"><w:rPr><w:caps/></w:rPr></w:style>";

    private static string R(string text, string properties = "") =>
        "<w:r>" + (properties.Length > 0 ? "<w:rPr>" + properties + "</w:rPr>" : string.Empty) + "<w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    // Enough tracked insertions that not every mixture is written out.
    private static readonly string Busy = string.Concat(Enumerable.Range(0, 13).Select(static i => "<w:ins" + Change + ">" + R(" word") + "</w:ins>"));

    private static byte[] Document(string paragraphProperties, string content) => Attacks.Docx(
        "<w:p>" + paragraphProperties + content + Busy + "</w:p>",
        b => b.Add("/word/styles.xml", Wml + "styles+xml", "<w:styles " + WNs + ">" + Styles + "</w:styles>").Rel("/word/document.xml", "rId2", "styles", "styles.xml"));

    private static (byte[] Output, RedactionReport Report) Redact(byte[] input, RedactionMatch match)
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(match);
        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        RedactionReport report = file.Redact(plan, output);
        return (output.ToArray(), report);
    }

    private static string All(byte[] zip)
    {
        using var archive = new ZipArchive(new MemoryStream(zip));
        var sb = new StringBuilder();
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            using var reader = new StreamReader(entry.Open());
            sb.Append(reader.ReadToEnd());
        }

        return sb.ToString();
    }

    private static void Removed(byte[] input, string gone, RedactionMatch? match = null)
    {
        (byte[] output, RedactionReport report) = Redact(input, match ?? RedactionMatch.Pattern(Pattern));
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        Assert.True(report.TotalReplacements > 0, "nothing replaced");
        Assert.DoesNotContain(gone, All(output), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("", "<w:vanish/>", "<w:rPrChange w:id=\"2\" w:author=\"a\"><w:rPr><w:vanish/></w:rPr></w:rPrChange>")]
    [InlineData("", "<w:vanish/>", "<w:rStyle w:val=\"Secretive\"/><w:vanish w:val=\"0\"/>")]
    [InlineData("<w:pPr><w:pStyle w:val=\"Quiet\"/></w:pPr>", "", "<w:vanish w:val=\"0\"/>")]
    public void TextHiddenOnceOrByAnOverriddenStyleIsReadWhereItShows(string paragraph, string hidden, string shown)
    {
        string direct = paragraph.Length > 0 ? "<w:vanish w:val=\"0\"/>" : string.Empty;
        Removed(Document(paragraph, R("QUO", direct) + R("zz", hidden) + R("KKA4419", shown)), "KKA4419");
    }

    [Fact]
    public void AStyleNamedOnlyBeforeAChangeCountsInTheRejectedView()
    {
        const string Paragraph = "<w:pPr><w:pPrChange w:id=\"3\" w:author=\"a\"><w:pPr><w:pStyle w:val=\"Quiet\"/></w:pPr></w:pPrChange></w:pPr>";
        Removed(Document(Paragraph, R("QUOK") + R("zz", "<w:vanish/>") + R("KA4419")), "KA4419");
    }

    [Theory]
    [InlineData("<w:rStyle w:val=\"Loud\"/>", "<w:rStyle w:val=\"Loud\"/><w:caps w:val=\"0\"/>", "quo", "KKA4419", "QUOKKA4419")]
    [InlineData("<w:caps/>", "<w:rPrChange w:id=\"2\" w:author=\"a\"><w:rPr><w:caps/></w:rPr></w:rPrChange>", "quo", "kka4419", "QUOkka4419")]
    public void CapitalsFollowTheFormattingOfEachState(string first, string second, string start, string end, string shown) =>
        Removed(Document(string.Empty, R(start, first) + R(end, second)), end, RedactionMatch.Literal(shown));

    private static string Choice(string requires, string choice, string fallback) =>
        "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:k=\"urn:example:unknown\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\">"
        + "<mc:Choice Requires=\"" + requires + "\">" + R(choice) + "</mc:Choice><mc:Fallback>" + R(fallback) + "</mc:Fallback></mc:AlternateContent>";

    [Theory]
    [InlineData("k", "w14")]
    [InlineData("w14", "k")]
    public void EachReaderTakesTheBranchOfTheNamespacesItUnderstands(string first, string second)
    {
        // Fallback of the first block, choice of the second, for a reader that knows only the second namespace.
        Removed(Document(string.Empty, R("QU") + Choice(first, "xx", "OK") + Choice(second, "KA", "yy") + R("4419")), ">4419<");
    }

    [Fact]
    public void TooManyNamespacesForEveryReaderAreNotVerified()
    {
        var content = new StringBuilder(R("QU"));
        for (int i = 0; i < 9; i++)
        {
            content.Append("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:n" + i + "=\"urn:example:" + i + "\"><mc:Choice Requires=\"n" + i + "\">" + R("a") + "</mc:Choice><mc:Fallback>" + R("b") + "</mc:Fallback></mc:AlternateContent>");
        }

        (_, RedactionReport report) = Redact(Document(string.Empty, content.ToString()), RedactionMatch.Pattern(Pattern));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.readings-unchecked" && g.Location.Contains("document.xml", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("<w:r><w:ptab w:relativeTo=\"margin\" w:alignment=\"right\" w:leader=\"none\"/></w:r>")]
    [InlineData("<w:r><w:tab/></w:r>")]
    [InlineData("<w:r><w:br/></w:r>")]
    [InlineData("<w:r><w:cr/></w:r>")]
    public void EveryKindOfSpaceEndsAWord(string space) =>
        Removed(Attacks.Docx("<w:p>" + R("Employee") + space + R("123-45-6789") + "</w:p>"), "6789", RedactionMatch.Pattern(@"\b\d{3}-\d{2}-\d{4}\b"));

    [Theory]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> MACROBUTTON NoMacro KKA4419 </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> GOTOBUTTON mark KKA4419 </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")]
    public void WhatAButtonFieldShowsReadsOnFromTheText(string field) => Removed(Attacks.Docx("<w:p>" + R("QUO") + field + "</w:p>"), "KKA4419", RedactionMatch.Literal(T));

    [Fact]
    public void AnOrdinaryButtonFieldVerifies() =>
        Removed(Attacks.Docx("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> MACROBUTTON NoMacro [Click here] </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" + R(" " + T) + "</w:p>"), T, RedactionMatch.Literal(T));

    [Fact]
    public void ALabelShownInCapitalsReadsOnIntoItsParagraph() => Removed(
        Attacks.Docx(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" + R("4419") + "</w:p>",
            b => b.Add("/word/numbering.xml", Wml + "numbering+xml", "<w:numbering " + WNs + "><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:suff w:val=\"nothing\"/><w:lvlText w:val=\"quokka\"/><w:rPr><w:caps/></w:rPr></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>")
                .Rel("/word/document.xml", "rId3", "numbering", "numbering.xml")),
        ">4419<",
        RedactionMatch.Literal(T));

    [Fact]
    public void CapitalsOfATableStylePartCount()
    {
        byte[] input = Attacks.Docx(
            "<w:tbl><w:tblPr><w:tblStyle w:val=\"Banded\"/></w:tblPr><w:tr><w:tc><w:p>" + R("quokka4419") + "</w:p></w:tc></w:tr></w:tbl>",
            b => b.Add("/word/styles.xml", Wml + "styles+xml", "<w:styles " + WNs + "><w:style w:type=\"table\" w:styleId=\"Banded\"><w:tblStylePr w:type=\"firstRow\"><w:rPr><w:caps/></w:rPr></w:tblStylePr></w:style></w:styles>")
                .Rel("/word/document.xml", "rId2", "styles", "styles.xml"));
        Removed(input, "quokka", RedactionMatch.Literal(T));
    }

    [Theory]
    [InlineData("\\Q\\U\\O\\K\\K\\A0")]
    [InlineData("&quot;QUOKKA&quot;0")]
    public void TextThatAConditionalFormatWouldShowIsReplaced(string code)
    {
        const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>4419</v></c></row>",
            extra: b => b.Add("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml", "<styleSheet xmlns=\"" + S + "\"><dxfs count=\"1\"><dxf><numFmt numFmtId=\"170\" formatCode=\"" + code + "\"/></dxf></dxfs></styleSheet>")
                .Rel("/xl/workbook.xml", "rId9", "styles", "styles.xml"),
            sheetExtra: "<conditionalFormatting sqref=\"A1\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>0</formula></cfRule></conditionalFormatting>");
        Removed(input, ">4419<", RedactionMatch.Literal(T));
    }

    [Theory]
    [InlineData("<cx:numDim type=\"val\"><cx:lvl ptCount=\"1\" formatCode=\"&quot;QUOKKA&quot;0\"><cx:pt idx=\"0\">4419</cx:pt></cx:lvl></cx:numDim>")]
    [InlineData("<cx:numDim type=\"val\"><cx:lvl ptCount=\"1\"><cx:pt idx=\"0\">4419</cx:pt></cx:lvl></cx:numDim><cx:dataLabels><cx:numFmt formatCode=\"\\Q\\U\\O\\K\\K\\A0\" sourceLinked=\"0\"/></cx:dataLabels>")]
    public void AChartexNumberFormatThatShowsTheTextLosesThePoint(string body)
    {
        string chart = "<cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"><cx:chartData><cx:data id=\"0\">" + body + "</cx:data></cx:chartData></cx:chartSpace>";
        byte[] input = Attacks.Docx("<w:p/>", b => b.Add("/word/charts/chartEx1.xml", "application/vnd.ms-office.chartex+xml", chart).Rel("/word/document.xml", "rId2", "chart", "charts/chartEx1.xml"));
        Removed(input, ">4419<", RedactionMatch.Literal(T));
    }

    [Theory]
    [InlineData("utf-8", "Name: J\u00fcrgen Quokka\n")]
    [InlineData("utf-16", "Name: J\u00fcrgen Quokka\n")]
    public void AnIncludedTextFileIsMatchedInItsOwnEncoding(string encoding, string text)
    {
        Encoding e = Encoding.GetEncoding(encoding);
        byte[] input = TextChunk([.. e.GetPreamble(), .. e.GetBytes(text)]);
        foreach (RedactionMatch match in new[] { RedactionMatch.Literal("J\u00fcrgen Quokka"), RedactionMatch.Pattern("J\u00fcrgen \\w+") })
        {
            (byte[] output, RedactionReport report) = Redact(input, match);
            Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
            using var archive = new ZipArchive(new MemoryStream(output));
            using var reader = new StreamReader(archive.GetEntry("word/chunk.txt")!.Open(), e);
            Assert.DoesNotContain("Quokka", reader.ReadToEnd(), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TextInAnUnrecordedCodePageIsNotVerified()
    {
        // "Ivan" in Windows-1251.
        (_, RedactionReport report) = Redact(TextChunk([0xC8, 0xE2, 0xE0, 0xED]), RedactionMatch.Literal("\u0418\u0432\u0430\u043D"));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Location == "word/chunk.txt");
    }

    private static byte[] TextChunk(byte[] content) => Attacks.Docx("<w:p/>", b => b.AddBytes("/word/chunk.txt", "text/plain", content).Rel("/word/document.xml", "rId2", "aFChunk", "chunk.txt"));
}
