using System.Text;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Redaction.Check;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// What the final check settles without help from the removal: values a workbook computes, the forms capitals show text in, and copies
// of removed text that belong to a file's design.
public sealed class FinalCheckAloneTests
{
    private const string Term = "QUOKKA4419";
    private const string Sml = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string Pml = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static byte[] Book(string rows, string after = "", string names = "") => new PackageBuilder()
        .Add("/xl/workbook.xml", Sml + "sheet.main+xml", $"<workbook xmlns=\"{S}\" xmlns:r=\"{R}\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>{(names.Length > 0 ? "<definedNames>" + names + "</definedNames>" : string.Empty)}</workbook>")
        .Add("/xl/worksheets/sheet1.xml", Sml + "worksheet+xml", $"<worksheet xmlns=\"{S}\"><sheetData>{rows}</sheetData>{after}</worksheet>")
        .Rel(null, "rId1", "officeDocument", "xl/workbook.xml")
        .Rel("/xl/workbook.xml", "rId1", "worksheet", "worksheets/sheet1.xml")
        .Build();

    private static RedactionReport Alone(byte[] written, string term = Term)
    {
        var report = new RedactionReport { VerificationRan = true };
        using Workbook workbook = Workbook.Open(new MemoryStream(written));
        FinalCheck.Run(written, [RedactionMatch.Literal(term)], new CheckTerms.Removed(), OfficeLimits.Default, report, default, workbook.CalculateForCheck);
        return report;
    }

    private static RedactionReport Alone(string body, string term, Action<PackageBuilder>? extra = null)
    {
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(Attacks.Docx(body, extra), [RedactionMatch.Literal(term)], new CheckTerms.Removed(), OfficeLimits.Default, report, default);
        return report;
    }

    private static string All(RedactionReport report) => string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors);

    private static string Str(string address, string text) => $"<c r=\"{address}\" t=\"inlineStr\"><is><t>{text}</t></is></c>";

    private const string Split = "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>QUO</t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t>KKA4419</t></is></c></row>";

    [Theory]
    [InlineData("", "<definedName name=\"Whole\">Sheet1!$A$1&amp;Sheet1!$B$1</definedName>")]
    [InlineData("", "<definedName name=\"Whole\">\"QUO\"&amp;\"KKA4419\"</definedName>")]
    [InlineData("<dataValidations count=\"1\"><dataValidation type=\"list\" sqref=\"C1\"><formula1>\"QUO\"&amp;\"KKA4419\"</formula1></dataValidation></dataValidations>", "")]
    public void WhatANameOrADropDownListShowsIsSearched(string after, string names)
    {
        RedactionReport report = Alone(Book(Split, after, names));
        Assert.False(report.Verified);
        Assert.NotEmpty(report.Survivors);
    }

    [Fact]
    public void AFormulaWithoutAStoredResultIsCalculated()
    {
        RedactionReport harmless = Alone(Book(Split + "<row r=\"2\"><c r=\"A2\"><f>LEN(A1&amp;B1)</f></c><c r=\"B2\" t=\"str\"><f>A1&amp;\"x\"</f></c></row>"));
        Assert.True(harmless.Verified, All(harmless));

        RedactionReport showing = Alone(Book(Split + "<row r=\"2\"><c r=\"A2\" t=\"str\"><f>A1&amp;B1</f></c></row>"));
        Assert.False(showing.Verified);
        Assert.Contains(showing.Survivors, static s => s.Location.Contains("Sheet1!A2", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("[1]Other!A1")]
    [InlineData("RTD(\"a\",\"b\",\"c\")")]
    [InlineData("NOSUCHFUNCTION(A1)")]
    public void AFormulaThatCannotBeWorkedOutIsNamed(string formula)
    {
        RedactionReport report = Alone(Book("<row r=\"2\"><c r=\"C2\" t=\"str\"><f>" + formula.Replace("\"", "&quot;", StringComparison.Ordinal) + "</f></c></row>"));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Location.StartsWith("Sheet1!C2", StringComparison.Ordinal));
    }

    [Fact]
    public void QuotedPiecesOfAFieldAreReadTogether()
    {
        RedactionReport report = Alone(
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> QUOTE \"QUO\" \"KKA4419\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>old</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>",
            Term);
        Assert.False(report.Verified);
    }

    [Theory]
    [InlineData("renewal", "Renewal", true)]
    [InlineData("Renewal", "RENEWAL", false)]
    [InlineData("renewal", "RENEWAL", false)]
    [InlineData("RENEWAL", "Renewal", true)]
    public void CapitalsShowStoredTextInUpperCaseAndNoOtherWay(string stored, string term, bool verified)
    {
        RedactionReport report = Alone(
            "<w:p><w:r><w:t>" + stored + "</w:t></w:r></w:p><w:p><w:r><w:rPr><w:caps/></w:rPr><w:t>x</w:t></w:r></w:p>", term);
        Assert.Equal(verified, report.Verified);
    }

    [Theory]
    [InlineData("sldLayout", "ppt/slideLayouts/slideLayout1.xml", "slideLayout+xml")]
    [InlineData("sldMaster", "ppt/slideMasters/slideMaster1.xml", "slideMaster+xml")]
    public void TheSameTextInASlideDesignStopsARegionAndCountsForAMatch(string root, string name, string type)
    {
        string xml = $"<p:{root} xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><p:cSld name=\"{Term}\"/></p:{root}>";
        byte[] written = new PackageBuilder().Add("/" + name, Pml + type, xml).Build();

        var removed = new CheckTerms.Removed();
        removed.Add(Term);
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(written, [], removed, OfficeLimits.Default, report, default);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-copy");
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-text-remains");

        var matched = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(written, [RedactionMatch.Literal(Term)], new CheckTerms.Removed(), OfficeLimits.Default, matched, default);
        Assert.NotEmpty(matched.Survivors);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TextInAMetafileCommentIsFoundOrNamed(bool wide)
    {
        byte[] text = wide ? Encoding.Unicode.GetBytes(Term) : Encoding.ASCII.GetBytes(Term);
        var emf = new MemoryStream();
        var w = new BinaryWriter(emf);
        int comment = 8 + 4 + ((text.Length + 3) & ~3);
        w.Write(1);
        w.Write(88);
        w.Write(new byte[32]);
        w.Write(0x464D4520);
        w.Write(new byte[88 - 44]);
        w.Write(70);
        w.Write(comment);
        w.Write(text.Length);
        w.Write(text);
        w.Write(new byte[comment - 12 - text.Length]);
        w.Write(14);
        w.Write(20);
        w.Write(new byte[12]);
        RedactionReport report = Alone("<w:p/>", Term, b => b.AddBytes("/word/media/image1.emf", "image/x-emf", emf.ToArray()).Rel("/word/document.xml", "rId2", "image", "media/image1.emf"));
        Assert.False(report.Verified, All(report));
    }

    [Fact]
    public void AFormulaCanBeEvaluatedBeforeAnythingIsCalculated()
    {
        using Workbook workbook = Workbook.Open(new MemoryStream(Book("<row r=\"1\">" + Str("A1", "a") + Str("B1", "b") + "</row>")));
        Assert.Equal("2", workbook.EvaluateFormula("COUNTA(A:B)", workbook.Sheets[0], 1, 3, 1, 3).ToString());
    }
}
