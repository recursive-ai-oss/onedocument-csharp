using System.Text;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// What a stored value is to a reader: a setting of the layout is not text, and capitals are only shown where formatting reaches.
public sealed class FinalCheckValueTests
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private const string Caps = "<w:p><w:r><w:rPr><w:caps/></w:rPr><w:t>x</w:t></w:r></w:p>";

    private static RedactionReport Check(byte[] package, string term)
    {
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(package, [RedactionMatch.Literal(term)], new CheckTerms.Removed(), OfficeLimits.Default, report, default);
        return report;
    }

    private static void Assert_(bool verified, byte[] package, string term)
    {
        RedactionReport report = Check(package, term);
        Assert.True(report.Verified == verified, string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors));
    }

    private const string Mc = "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"";

    private static string R(string text, string properties = "") => "<w:r>" + (properties.Length > 0 ? "<w:rPr>" + properties + "</w:rPr>" : string.Empty) + "<w:t>" + text + "</w:t></w:r>";

    private static string Choice(string runs) => "<mc:AlternateContent " + Mc + "><mc:Choice Requires=\"w14\">" + runs + "</mc:Choice></mc:AlternateContent>";

    private const string Hidden = "<w:vanish/>";

    private const string White = "<w:color w:val=\"FFFFFF\"/>";

    // What one switch shows or hides is read together: letters are not picked out of it one by one.
    public static TheoryData<string, bool> Flows => new()
    {
        { Choice(R("fur") + R("zz") + R("ther")), true },
        { Choice(R("fur")) + R("ther"), false },
        { R("fur") + Choice(R("zz")) + R("ther"), false },
        { Choice(R("fur")) + Choice(R("zz")) + Choice(R("ther")), false },
        { Choice(R("fur") + "<w:del w:id=\"1\" w:author=\"a\"><w:r><w:delText>zz</w:delText></w:r></w:del>" + R("ther")), false },
        { Choice(R("fur") + R("zz", Hidden) + R("ther")), false },
        { R("fur", Hidden) + R("zz", Hidden) + R("ther", Hidden), true },
        { R("fur") + R("zz", Hidden) + R("qq", Hidden) + R("ther"), false },
        { R("fur", Hidden) + R("zz", Hidden + "<w:b/>") + R("ther", Hidden), false },
        { R("fur", White) + R("zz", White) + R("ther", White), false },
    };

    // What the check reads of metafile text.
    [Theory]
    [InlineData(0x062F, false)]
    [InlineData(0x0999, false)]
    [InlineData(0x0213, true)]
    public void AMetafileRecordThatMayWriteTextIsReadOrNamed(int function, bool verified)
    {
        byte[] wmf = Wmf([4, 0, 0, 0, (byte)function, (byte)(function >> 8), 1, 0]);
        Assert_(verified, Picture(wmf), "quokka");
    }

    [Theory]
    [InlineData(0, "quokka", true)]
    [InlineData(204, "quokka", true)]
    [InlineData(0, "qu\u00F6kka", true)]
    [InlineData(204, "qu\u00F6kka", false)]
    public void EightBitMetafileTextNeedsAKnownCharacterSet(int characterSet, string term, bool verified)
    {
        byte[] font = new byte[2 * 3 + 18 + 2];
        font[0] = (byte)(font.Length / 2);
        font[4] = 0xFB;
        font[5] = 0x02;
        font[6 + 13] = (byte)characterSet;
        byte[] wmf = Wmf([.. font, 6, 0, 0, 0, 0x21, 0x05, 2, 0, 0xE0, 0xE1, 0, 0]);
        Assert_(verified, Picture(wmf), term);
    }

    private static byte[] Wmf(byte[] records) => [1, 0, 9, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, .. records, 3, 0, 0, 0, 0, 0];

    private static byte[] Picture(byte[] wmf) => Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/image1.wmf", "image/x-wmf", wmf)
        .Rel("/word/document.xml", "rId20", "image", "/word/media/image1.wmf"));

    // A bound date control writes the stored date in its own words when the file is opened.
    [Theory]
    [InlineData("d MMMM yyyy", "en-GB", false)]
    [InlineData("d MMMM yyyy", "de-DE", false)]
    [InlineData("yyyy", "de-DE", true)]
    public void AStoredDateIsSearchedAsABoundControlShowsIt(string format, string language, bool verified)
    {
        string body = "<w:sdt><w:sdtPr><w:dataBinding w:xpath=\"/a\" w:storeItemID=\"{6668398D-A668-4E3E-A5EB-62B293D839F1}\"/><w:date><w:dateFormat w:val=\"" + format + "\"/><w:lid w:val=\"" + language
            + "\"/></w:date></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>";
        byte[] package = Attacks.Docx(body, b => b.AddBytes("/customXml/item1.xml", "application/xml", Encoding.UTF8.GetBytes("<a>1987-03-05T00:00:00</a>"))
            .Rel("/word/document.xml", "rId20", "customXml", "/customXml/item1.xml"));
        Assert_(verified, package, "5 March 1987");
    }

    [Fact]
    public void ABoundDateInAnotherLanguageCannotSpellPlainWords()
    {
        const string Body = "<w:sdt><w:sdtPr><w:dataBinding w:xpath=\"/a\" w:storeItemID=\"{6668398D-A668-4E3E-A5EB-62B293D839F1}\"/><w:date><w:dateFormat w:val=\"d MMMM yyyy\"/><w:lid w:val=\"de-DE\"/></w:date></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>";
        Assert_(true, Attacks.Docx(Body, b => b.AddBytes("/customXml/item1.xml", "application/xml", Encoding.UTF8.GetBytes("<a>1987-03-05</a>"))
            .Rel("/word/document.xml", "rId20", "customXml", "/customXml/item1.xml")), "Quokkason");
    }

    // customXml is searched as data, however a binding would reach it.
    [Fact]
    public void DataABindingReachesIsSearched() => Assert_(false, Attacks.Docx("<w:p/>", b => b.AddBytes("/customXml/item1.xml", "application/xml", Encoding.UTF8.GetBytes("<o><a><customer>Quokkason</customer></a></o>"))
        .Rel("/word/document.xml", "rId20", "customXml", "/customXml/item1.xml")), "Quokkason");

    [Theory]
    [InlineData("<w:r><w:t>419</w:t></w:r>", true)]
    [InlineData("", false)]
    public void ASetFieldBuiltFromAFieldWithoutAResultIsNamed(string result, bool verified)
    {
        static string Mark(string type) => "<w:r><w:fldChar w:fldCharType=\"" + type + "\"/></w:r>";
        static string Code(string text) => "<w:r><w:instrText xml:space=\"preserve\">" + text + "</w:instrText></w:r>";
        string body = "<w:p>" + Mark("begin") + Code(" SET x ") + Mark("begin") + Code(" = 400 + 19 ") + Mark("separate") + result + Mark("end") + Mark("end") + "</w:p>";
        Assert_(verified, Attacks.Docx(body), "quokka");
    }

    [Theory]
    [InlineData("<w:p><w:pPr><w:ind w:left=\"center\"/></w:pPr></w:p>", "center")]
    [InlineData("<w:p><w:pPr><w:jc w:val=\"4419\"/></w:pPr></w:p>", "4419")]
    public void AWordOfAnotherAttributeIsNotASetting(string body, string term) => Assert_(false, Attacks.Docx(body), term);

    [Theory]
    [MemberData(nameof(Flows))]
    public void WhatGoesTogetherIsReadTogether(string runs, bool verified) => Assert_(verified, Attacks.Docx("<w:p>" + runs + "</w:p>"), "further");

    // Removed text is a copy wherever it stands, also in the cell that an array formula still reads it from.
    [Theory]
    [InlineData("", "Quillfeather secret", false)]
    [InlineData("<c r=\"A2\" t=\"inlineStr\"><is><t>Quillfeather secret</t></is></c>", "0", false)]
    public void RemovedTextBesideAnArrayFormulaStopsVerification(string source, string spilled, bool verified)
    {
        byte[] package = Attacks.Xlsx("<row r=\"1\"><c r=\"C1\" t=\"str\"><f t=\"array\" ref=\"C1:C2\">A2:A3</f><v>Quillfeather secret</v></c></row><row r=\"2\">"
            + source + "<c r=\"C2\" t=\"str\"><v>" + spilled + "</v></c></row>");
        var removed = new CheckTerms.Removed();
        removed.Add("Quillfeather secret");
        using var workbook = Spreadsheets.Workbook.Open(new MemoryStream(package));
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(package, [], removed, OfficeLimits.Default, report, default, workbook.CalculateForCheck);
        Assert.True(report.Verified == verified, string.Join("; ", report.Gaps));
    }

    [Theory]
    [InlineData("Anchor", "1, 4419, 0, 2", true)]
    [InlineData("Row", "4419", true)]
    [InlineData("Row", "flat 4419", false)]
    [InlineData("FmlaLink", "4419", false)]
    public void WhereALegacyDrawingSitsIsNotText(string element, string text, bool verified)
    {
        byte[] vml = Encoding.UTF8.GetBytes("<xml xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><x:ClientData><x:" + element + ">" + text + "</x:" + element + "></x:ClientData></xml>");
        Assert_(verified, Attacks.Docx("<w:p/>", b => b.AddBytes("/word/drawings/vmlDrawing1.vml", "application/vnd.openxmlformats-officedocument.vmlDrawing", vml)
            .Rel("/word/document.xml", "rId20", "vmlDrawing", "/word/drawings/vmlDrawing1.vml")), "4419");
    }

    [Fact]
    public void ANameOfAContentKindIsListedNotRefused()
    {
        byte[] package = Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/image1.png", "image/png", [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]));
        RedactionReport report = Check(package, "image");
        Assert.DoesNotContain(report.Survivors, static s => s.Location.Contains("Content_Types", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("<w:p><w:pPr><w:ind w:left=\"4419\" w:hanging=\"360\"/><w:spacing w:after=\"4419\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"4419\"/><w:color w:val=\"AA4419\"/></w:rPr><w:t>x</w:t></w:r></w:p>", true)]
    [InlineData("<w:p w:rsidR=\"00441900\"><w:r><w:t>x</w:t></w:r></w:p>", true)]
    [InlineData("<w:sdt><w:sdtPr><w:dataBinding w:xpath=\"/a\" w:storeItemID=\"{66684419-A668-4E3E-A5EB-62B293D839F1}\"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>", true)]
    [InlineData("<w:sdt><w:sdtPr><w:dataBinding w:xpath=\"/a\" w:storeItemID=\"4419 Main Street\"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>", false)]
    [InlineData("<w:p><w:r><w:t>4419</w:t></w:r></w:p>", false)]
    [InlineData("<w:p><w:pPr><w:ind w:left=\"4419 km\"/></w:pPr></w:p>", false)]
    [InlineData("<w:p><w:pPr><w:ind w:note=\"4419\"/></w:pPr></w:p>", false)]
    [InlineData("<w:p><w:sdt><w:sdtPr><w:alias w:val=\"4419\"/></w:sdtPr><w:sdtContent/></w:sdt></w:p>", false)]
    [InlineData("<w:p/><w:sectPr><w:pgNumType w:start=\"4419\"/></w:sectPr>", false)]
    public void ASettingIsNotTextAReaderSees(string body, bool verified) => Assert_(verified, Attacks.Docx(body), "4419");

    private static byte[] WithProperty(string body) => Attacks.Docx(body, b => b.AddBytes("/docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml",
        Encoding.UTF8.GetBytes("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Class\"><vt:lpwstr>Official</vt:lpwstr></property></Properties>")));

    [Fact]
    public void CapitalsDoNotReachWhatNothingFormats() => Assert_(true, WithProperty(Caps), "OFFICIAL");

    [Theory]
    [InlineData("<w:p><w:r><w:rPr><w:caps/></w:rPr><w:t>Official</w:t></w:r></w:p>")]
    public void CapitalsReachTheBody(string body) => Assert_(false, Attacks.Docx(body), "OFFICIAL");

    // A field or a content control brings the property into the body, where it is formatted.
    [Theory]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> DOCPRO</w:instrText></w:r><w:r><w:instrText>PERTY Class </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>")]
    [InlineData("<w:sdt><w:sdtPr><w:dataBinding w:xpath=\"/a\" w:storeItemID=\"{6668398D-A668-4E3E-A5EB-62B293D839F1}\"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>")]
    public void APropertyTheBodyShowsCanBeSeenInCapitals(string body) => Assert_(false, WithProperty(Caps + body), "OFFICIAL");

    [Fact]
    public void CapitalsOfADocumentDoNotReachAWorkbookItHolds()
    {
        byte[] held = Attacks.Docx("<w:p><w:r><w:t>Official</w:t></w:r></w:p>");
        byte[] plain = Attacks.Docx(Caps, b => b.AddBytes("/word/embeddings/held.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", held)
            .Rel("/word/document.xml", "rId20", "package", "/word/embeddings/held.docx"));
        Assert_(true, plain, "OFFICIAL");
    }
}
