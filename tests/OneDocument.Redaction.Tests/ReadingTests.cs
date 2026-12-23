using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// A match has to be found however a reader may read the text: tracked changes accepted or rejected, hidden text shown or not, either branch of
// alternate content, and any mix of these.
public class ReadingTests
{
    private const string T = Attacks.T;
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Sml = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string WNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string Change = " w:id=\"1\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"";

    private static string R(string text, string properties = "") =>
        "<w:r>" + (properties.Length > 0 ? "<w:rPr>" + properties + "</w:rPr>" : string.Empty) + "<w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    private static string P(params string[] content) => "<w:p>" + string.Concat(content) + "</w:p>";

    private static string Marked(string mark, params string[] content) => "<w:p><w:pPr><w:rPr>" + mark + "</w:rPr></w:pPr>" + string.Concat(content) + "</w:p>";

    private static string Del(string text) => "<w:del" + Change + "><w:r><w:delText>" + text + "</w:delText></w:r></w:del>";

    private static string Ins(string text) => "<w:ins" + Change + ">" + R(text) + "</w:ins>";

    private static string Ac(string choice, string fallback) =>
        "<mc:AlternateContent xmlns:mc=\"" + Mc + "\" xmlns:k=\"urn:example:unknown\"><mc:Choice Requires=\"k\">" + choice
        + "</mc:Choice><mc:Fallback>" + fallback + "</mc:Fallback></mc:AlternateContent>";

    private static string Styles(string inner) => "<w:styles " + WNs + ">" + inner + "</w:styles>";

    private static byte[] WithStyles(string body, string styles) => Attacks.Docx(body, b => b
        .Add("/word/styles.xml", Wml + "styles+xml", Styles(styles))
        .Rel("/word/document.xml", "rId2", "styles", "styles.xml"));

    private const string HidingStyles =
        "<w:style w:type=\"character\" w:styleId=\"Secretive\"><w:rPr><w:vanish/></w:rPr></w:style>"
        + "<w:style w:type=\"character\" w:styleId=\"Child\"><w:basedOn w:val=\"Secretive\"/></w:style>"
        + "<w:style w:type=\"paragraph\" w:styleId=\"Quiet\"><w:rPr><w:vanish/></w:rPr></w:style>"
        + "<w:style w:type=\"table\" w:styleId=\"Grid\"><w:rPr><w:webHidden/></w:rPr></w:style>";

    public static readonly Dictionary<string, byte[]> Cases = new()
    {
        ["deleted"] = Attacks.Docx(P(R("QUO"), Del("zz"), R("KKA4419"))),
        ["moved-from"] = Attacks.Docx(P(R("QUO"), "<w:moveFrom" + Change + ">" + R("zz") + "</w:moveFrom>", R("KKA4419"))),
        ["moved-to"] = Attacks.Docx(P(R("QUO"), "<w:moveTo" + Change + ">" + R("zz") + "</w:moveTo>", R("KKA4419"))),
        ["inserted"] = Attacks.Docx(P(R("QUO"), Ins("zz"), R("KKA4419"))),
        ["deleted-and-inserted"] = Attacks.Docx(P(R("QUO"), Del("zz"), Ins("yy"), R("KKA4419"))),
        ["inserted-inside-deleted"] = Attacks.Docx(P(R("QUO"), "<w:ins" + Change + "><w:del" + Change + "><w:r><w:delText>zz</w:delText></w:r></w:del></w:ins>", R("KKA4419"))),
        ["deleted-part-of-secret"] = Attacks.Docx(P(R("QUO"), Del("KKA"), Ins("zz"), R("4419"))),
        ["hidden"] = Attacks.Docx(P(R("QUO"), R("zz", "<w:vanish/>"), R("KKA4419"))),
        ["web-hidden"] = Attacks.Docx(P(R("QUO"), R("zz", "<w:webHidden/>"), R("KKA4419"))),
        ["spec-hidden"] = Attacks.Docx(P(R("QUO"), R("zz", "<w:specVanish/>"), R("KKA4419"))),
        ["hidden-before-a-change"] = Attacks.Docx(P(R("QUO"), R("zz", "<w:rPrChange" + Change + "><w:rPr><w:vanish/></w:rPr></w:rPrChange>"), R("KKA4419"))),
        ["hidden-by-style"] = WithStyles(P(R("QUO"), R("zz", "<w:rStyle w:val=\"Child\"/>"), R("KKA4419")), HidingStyles),
        ["hidden-by-paragraph-style"] = WithStyles("<w:p><w:pPr><w:pStyle w:val=\"Quiet\"/></w:pPr>" + R("QUO") + R("zz") + R("KKA4419") + "</w:p>", HidingStyles),
        ["hidden-by-table-style"] = WithStyles("<w:tbl><w:tblPr><w:tblStyle w:val=\"Grid\"/></w:tblPr><w:tr><w:tc>" + P(R("QUO"), R("zz"), R("KKA4419")) + "</w:tc></w:tr></w:tbl>", HidingStyles),
        ["ruby"] = Attacks.Docx(P(R("QUO"), "<w:r><w:ruby><w:rt>" + R("zz") + "</w:rt><w:rubyBase>" + R("KKA") + "</w:rubyBase></w:ruby></w:r>", R("4419"))),
        ["both-branches"] = Attacks.Docx(P(R("QUO"), Ac(R("KKA"), R("KKA")), R("4419"))),
        ["fallback-only"] = Attacks.Docx(P(R("QUOK"), Ac(R("xx"), R("KA4419")))),
        ["one-branch-then-text"] = Attacks.Docx(P(Ac(R("QUOK"), R("other")), R("KA4419 z"))),
        ["second-copy"] = Attacks.Docx(P(R("a QUOK"), Ac(R("KA4419"), R("KA4419")))),
        ["extension-element"] = Attacks.Docx(P(R("QUO"), "<x:extra xmlns:x=\"urn:example:extra\">" + R("zz") + "</x:extra>", R("KKA4419"))),
        ["deleted-paragraph-mark"] = Attacks.Docx(Marked("<w:del" + Change + "/>", R("QUO")) + P(R("KKA4419"))),
        ["inserted-paragraph-mark"] = Attacks.Docx(Marked("<w:ins" + Change + "/>", R("QUO")) + P(R("KKA4419"))),
        ["hidden-paragraph-mark"] = Attacks.Docx(Marked("<w:vanish/>", R("QUO")) + P(R("KKA4419"))),
        ["deleted-paragraph-between"] = Attacks.Docx(Marked("<w:del" + Change + "/>", R("QUO")) + Marked("<w:del" + Change + "/>", Del("zz")) + P(R("KKA4419"))),
        ["deleted-mark-before-a-table"] = Attacks.Docx(Marked("<w:del" + Change + "/>", R("QUO")) + "<w:tbl><w:tr><w:tc>" + P(R("cell")) + "</w:tc></w:tr></w:tbl>" + P(R("KKA4419"))),
        ["cell"] = Attacks.Docx("<w:tbl><w:tr><w:tc>" + P(R("QUO"), Del("zz"), R("KKA4419")) + "</w:tc></w:tr></w:tbl>"),
        ["content-control"] = Attacks.Docx(P(R("QUO"), "<w:sdt><w:sdtContent>" + Del("zz") + R("KKA") + "</w:sdtContent></w:sdt>", R("4419"))),
        ["field-result"] = Attacks.Docx(P("<w:fldSimple w:instr=\" REF x \">" + R("QUO") + Del("zz") + R("KKA4419") + "</w:fldSimple>")),
        ["field-code"] = Attacks.Docx(P("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF QUO</w:instrText></w:r><w:del" + Change
            + "><w:r><w:delInstrText>zz</w:delInstrText></w:r></w:del><w:r><w:instrText>KKA4419</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")),
        ["text-box"] = Attacks.Docx(P("<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:textbox><w:txbxContent>" + P(R("QUO"), Del("zz"), R("KKA4419")) + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>")),
        ["comment"] = Attacks.Docx(P(R("x")), b => b
            .Add("/word/comments.xml", Wml + "comments+xml", "<w:comments " + WNs + "><w:comment w:id=\"0\" w:author=\"a\">" + P(R("QUO"), Del("zz"), R("KKA4419")) + "</w:comment></w:comments>")
            .Rel("/word/document.xml", "rId2", "comments", "comments.xml")),
        ["footnote"] = Attacks.Docx(P(R("x")), b => b
            .Add("/word/footnotes.xml", Wml + "footnotes+xml", "<w:footnotes " + WNs + "><w:footnote w:id=\"1\">" + P(R("QUO"), R("zz", "<w:vanish/>"), R("KKA4419")) + "</w:footnote></w:footnotes>")
            .Rel("/word/document.xml", "rId2", "footnotes", "footnotes.xml")),
        ["endnote"] = Attacks.Docx(P(R("x")), b => b
            .Add("/word/endnotes.xml", Wml + "endnotes+xml", "<w:endnotes " + WNs + "><w:endnote w:id=\"1\">" + Marked("<w:del" + Change + "/>", R("QUO")) + P(R("KKA4419")) + "</w:endnote></w:endnotes>")
            .Rel("/word/document.xml", "rId2", "endnotes", "endnotes.xml")),
        ["header"] = Attacks.Docx(P(R("x")), b => b
            .Add("/word/header1.xml", Wml + "header+xml", "<w:hdr " + WNs + ">" + P(R("QUO"), Ins("zz"), R("KKA4419")) + "</w:hdr>")
            .Rel("/word/document.xml", "rId2", "header", "header1.xml")),
        ["footer"] = Attacks.Docx(P(R("x")), b => b
            .Add("/word/footer1.xml", Wml + "footer+xml", "<w:ftr " + WNs + ">" + P(R("QUOK"), Ac(R("xx"), R("KA4419"))) + "</w:ftr>")
            .Rel("/word/document.xml", "rId2", "footer", "footer1.xml")),
        ["vector-text-box"] = Attacks.Docx(P("<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:textbox><div><font>QUO</font><font>KKA4419</font></div></v:textbox></v:shape></w:pict></w:r>")),
        ["svg-picture"] = Attacks.Docx(P(R("x")), b => b
            .Add("/word/media/image1.svg", "image/svg+xml", "<svg xmlns=\"http://www.w3.org/2000/svg\"><text><tspan>QUO</tspan><tspan display=\"none\">zz</tspan><tspan>KKA4419</tspan></text></svg>")
            .Rel("/word/document.xml", "rId2", "image", "media/image1.svg")),
    };

    public static TheoryData<string> Names => [.. Cases.Keys];

    private static RedactionPlan Plan(params RedactionMatch[] matches)
    {
        var plan = new RedactionPlan();
        foreach (RedactionMatch m in matches.Length > 0 ? matches : [RedactionMatch.Literal(T)])
        {
            plan.Matches.Add(m);
        }

        return plan;
    }

    private static (byte[] Output, RedactionReport Report) Redact(byte[] input, RedactionPlan plan)
    {
        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        RedactionReport report = file.Redact(plan, output);
        return (output.ToArray(), report);
    }

    // Every text a reader could assemble a piece from: the text nodes of the XML entries.
    private static string Written(byte[] zip)
    {
        var sb = new StringBuilder();
        using var archive = new ZipArchive(new MemoryStream(zip));
        foreach (ZipArchiveEntry entry in archive.Entries.Where(static e => e.Name.EndsWith(".xml", StringComparison.Ordinal) || e.Name.EndsWith(".svg", StringComparison.Ordinal)))
        {
            using Stream stream = entry.Open();
            foreach (XText node in XDocument.Load(stream).DescendantNodes().OfType<XText>())
            {
                sb.Append(node.Value).Append('|');
            }
        }

        return sb.ToString();
    }

    private static List<int> CheckOnly(byte[] zip, RedactionPlan plan)
    {
        var report = new RedactionReport();
        var context = new RedactionContext(plan, report, OfficeLimits.Default);
        new RedactionVerifier(context).Verify(zip);
        return [.. report.Survivors.Select(static s => s.MatchIndex)];
    }

    [Theory]
    [MemberData(nameof(Names))]
    public void AMatchIsRemovedFromEveryReading(string name)
    {
        (byte[] output, RedactionReport report) = Redact(Cases[name], Plan());
        // An element the format does not define could show the text around it in some way, so such a file is never verified.
        Assert.True(report.Verified == (name != "extension-element"), string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        string written = Written(output);
        foreach (string piece in (string[])["QUO", "KKA", "4419", "KA4419"])
        {
            Assert.DoesNotContain(piece, written, StringComparison.Ordinal);
        }

        foreach (bool? accept in (bool?[])[null, true, false])
        {
            using Document doc = Document.Open(new MemoryStream(output));
            if (accept is { } a)
            {
                _ = a ? doc.Revisions.AcceptAll() : doc.Revisions.RejectAll();
            }

            Assert.DoesNotContain(T, doc.ExtractText(), StringComparison.Ordinal);
        }
    }

    // The verification is a separate reading: by itself it finds the match in each untouched input.
    [Theory]
    [MemberData(nameof(Names))]
    public void TheVerificationAloneFindsTheMatch(string name)
    {
        Assert.NotEmpty(CheckOnly(Cases[name], Plan()));
        Assert.NotEmpty(CheckOnly(Cases[name], Plan(RedactionMatch.Pattern("QUOKKA[0-9]{4}"))));
        Assert.NotEmpty(CheckOnly(Cases[name], Plan(RedactionMatch.Literal("quokka4419", ignoreCase: true))));
    }

    [Theory]
    [MemberData(nameof(Names))]
    public void APatternIsRemovedFromEveryReading(string name)
    {
        (byte[] output, RedactionReport report) = Redact(Cases[name], Plan(RedactionMatch.Pattern("QUOKKA[0-9]{4}")));
        // An element the format does not define could show the text around it in some way, so such a file is never verified.
        Assert.True(report.Verified == (name != "extension-element"), string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        string written = Written(output);
        foreach (string piece in (string[])["QUO", "KKA", "4419"])
        {
            Assert.DoesNotContain(piece, written, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TextThatNoReadingJoinsIsKept()
    {
        byte[] input = Attacks.Docx(P(R("QUO"), R("zz"), R("KKA4419")) + P(R("QUO")) + P(R("KKA4419"), Del("old")) + WithoutSecret());
        (byte[] output, RedactionReport report) = Redact(input, Plan());
        Assert.True(report.Verified);
        Assert.Equal(0, report.TotalReplacements);
        Assert.Contains("QUO|zz|KKA4419|QUO|KKA4419|old|", Written(output), StringComparison.Ordinal);

        static string WithoutSecret() => Marked("<w:del" + Change + "/>", R("tail"));
    }

    [Fact]
    public void AMatchThatStartsAtATabStillMarksTheTextItRemoves()
    {
        byte[] input = Attacks.Docx(P(R("a"), "<w:r><w:tab/></w:r>", Del("zz"), R("KKA4419")));
        (byte[] output, RedactionReport report) = Redact(input, Plan(RedactionMatch.Literal("\tKKA4419")));
        Assert.True(report.Verified, string.Join("; ", report.Survivors));
        Assert.Contains("a|zz|\u2588\u2588\u2588\u2588\u2588\u2588\u2588|", Written(output), StringComparison.Ordinal);
    }

    // Indentation inside a vector text box is not an alternative reading, however much of it there is.
    [Fact]
    public void AnIndentedVectorTextBoxStaysWithinThePatternLimit()
    {
        string runs = string.Concat(Enumerable.Range(0, 20).Select(static i => "\r\n    <font>w" + i + "</font>"));
        byte[] input = Attacks.Docx(P("<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:textbox><div>" + runs + "<font>QUO</font><font>KKA4419</font></div></v:textbox></v:shape></w:pict></w:r>"));
        (byte[] output, RedactionReport report) = Redact(input, Plan(RedactionMatch.Pattern("QUOKKA[0-9]{4}")));
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        Assert.DoesNotContain("KKA", Written(output), StringComparison.Ordinal);
    }

    [Fact]
    public void ManyAlternativesAreStillExactForLiterals()
    {
        var parts = new StringBuilder();
        for (int i = 0; i < T.Length; i++)
        {
            parts.Append(R(T[i].ToString())).Append(Del("-")).Append(Ins("+")).Append(Ac(R("*"), R("/")));
        }

        (byte[] output, RedactionReport report) = Redact(Attacks.Docx(P(parts.ToString())), Plan());
        Assert.True(report.Verified, string.Join("; ", report.Survivors));
        Assert.DoesNotContain("Q", Written(output), StringComparison.Ordinal);
    }

    private const string Pattern = "QUOKKA[0-9]{4}";

    // Mixtures of accepted and rejected changes are too many to try with a pattern; the views a reader can choose are, and the report says so.
    [Fact]
    public void APatternOverTooManyMixturesTriesTheViewsAndSaysSo()
    {
        var parts = new StringBuilder(R("QUOK"));
        for (int i = 0; i < 40; i++)
        {
            parts.Append(Del("z")).Append(Ins("y"));
        }

        parts.Append(R("KA4419"));
        (_, RedactionReport report) = Redact(Attacks.Docx(P(parts.ToString())), Plan(RedactionMatch.Pattern(Pattern)));
        Assert.True(report.Verified, string.Join("; ", report.Survivors));
        Assert.Contains(report.Gaps, g => g.Code == "redaction.mixtures-not-tried" && g.Location.Contains("document.xml", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(7, false)]
    [InlineData(20, false)]
    [InlineData(7, true)]
    [InlineData(20, true)]
    public void APatternIsFoundWithAllChangesAcceptedOrAllRejected(int changes, bool rejected)
    {
        var parts = new StringBuilder(R("QUOK"));
        for (int i = 0; i < changes; i++)
        {
            parts.Append(rejected ? Ins("z") : Del("z"));
        }

        parts.Append(R("KA4419"));
        (byte[] output, RedactionReport report) = Redact(Attacks.Docx(P(parts.ToString())), Plan(RedactionMatch.Pattern(Pattern)));
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        Assert.DoesNotContain("QUOK", Written(output), StringComparison.Ordinal);
        Assert.DoesNotContain("4419", Written(output), StringComparison.Ordinal);
    }

    // Every paragraph mark is a tracked change, so the whole document is one stretch of text that can be read in very many ways.
    [Theory]
    [InlineData(500)]
    [InlineData(5_000)]
    public void ALongRedlineVerifiesAPatternInTimeInProportionToItsLength(int paragraphs)
    {
        var body = new StringBuilder();
        for (int i = 0; i < paragraphs; i++)
        {
            body.Append(Marked("<w:ins" + Change + "/>", R("Clause " + i + " of the agreement. "), Ins("Added wording. "), Del("Old wording. ")));
        }

        body.Append(Marked("<w:del" + Change + "/>", R("QUOKKA"))).Append(P(R("4419")));
        var watch = System.Diagnostics.Stopwatch.StartNew();
        (byte[] output, RedactionReport report) = Redact(Attacks.Docx(body.ToString()), Plan(RedactionMatch.Pattern(Pattern)));
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps.Take(3)));
        Assert.DoesNotContain("4419|", Written(output), StringComparison.Ordinal);
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(60), watch.Elapsed.ToString());
    }

    [Fact]
    public void TensOfThousandsOfAlternativesStayBounded()
    {
        string run = string.Concat(Enumerable.Repeat(R("a") + Del("b") + Ins("c"), 20_000));
        byte[] input = Attacks.Docx(P(run, R("QUO"), Del("zz"), R("KKA4419")));
        (_, RedactionReport literal) = Redact(input, Plan());
        Assert.True(literal.Verified, string.Join("; ", literal.Survivors));
        (_, RedactionReport pattern) = Redact(input, Plan(RedactionMatch.Pattern(Pattern)));
        Assert.True(pattern.Verified, string.Join("; ", pattern.Survivors));
        Assert.Contains(pattern.Gaps, static g => g.Code == "redaction.mixtures-not-tried");
    }

    [Theory]
    [InlineData("/word/afchunk.html", "text/html", "<p>QUO<del>zz</del>KKA4419</p>")]
    [InlineData("/word/embeddings/oleObject1.bin", "application/vnd.openxmlformats-officedocument.oleObject", "\u0001\u0002 object data")]
    [InlineData("/word/afchunk.rtf", "application/rtf", "{\\rtf1 QUO{\\v zz}KKA4419}")]
    public void ContentThatCannotBeReadIsNotVerifiedAndIsNamed(string name, string contentType, string content)
    {
        byte[] input = Attacks.Docx(P(R("x")), b => b.Add(name, contentType, content).Rel("/word/document.xml", "rId2", "aFChunk", name["/word/".Length..]));
        (_, RedactionReport report) = Redact(input, Plan());
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, g => g.Code == "redaction.unchecked" && g.Location == name[1..]);

        // With only a region there is no text to look for.
        var regions = new RedactionPlan();
        regions.Regions.Add(new ParagraphRegion(0, 0));
        (_, RedactionReport regionReport) = Redact(input, regions);
        Assert.False(regionReport.Verified); // the written file still holds content that cannot be read
    }

    [Fact]
    public void PropertiesAndCustomXmlAreSearched()
    {
        byte[] input = Attacks.Docx(P(R("x")), b => b
            .Add("/docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml", "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\"><property name=\"p\" pid=\"2\">" + T + "</property></Properties>")
            .Add("/customXml/item1.xml", "application/xml", "<root a=\"" + T + "\"><b>" + T + "</b></root>")
            .Rel(null, "rId2", "custom-properties", "docProps/custom.xml")
            .Rel("/word/document.xml", "rId3", "customXml", "../customXml/item1.xml"));
        (byte[] output, RedactionReport report) = Redact(input, Plan());
        Assert.True(report.Verified, string.Join("; ", report.Survivors));
        Assert.DoesNotContain("QUOKKA", Written(output), StringComparison.Ordinal);
    }

    [Fact]
    public void AnEmbeddedDocumentIsReadTheSameWay()
    {
        byte[] inner = Attacks.Docx(P(R("QUO"), Del("zz"), R("KKA4419")));
        byte[] input = Attacks.Docx(P(R("x")), b => b.AddBytes("/word/embeddings/inner.docx", Wml + "document", inner).Rel("/word/document.xml", "rId2", "package", "embeddings/inner.docx"));
        Assert.NotEmpty(CheckOnly(input, Plan()));
        (byte[] output, RedactionReport report) = Redact(input, Plan());
        Assert.True(report.Verified, string.Join("; ", report.Survivors));
        using var archive = new ZipArchive(new MemoryStream(output));
        using var ms = new MemoryStream();
        using (Stream s = archive.GetEntry("word/embeddings/inner.docx")!.Open())
        {
            s.CopyTo(ms);
        }

        Assert.DoesNotContain("KKA", Written(ms.ToArray()), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<si><r><t>QUO</t></r><mc:AlternateContent xmlns:mc=\"" + Mc + "\"><mc:Choice Requires=\"k\" xmlns:k=\"urn:k\"><r><t>KKA</t></r></mc:Choice><mc:Fallback><r><t>KKA</t></r></mc:Fallback></mc:AlternateContent><r><t>4419</t></r></si>", "")]
    [InlineData("<si><t>x</t></si>", "<headerFooter><oddHeader>&amp;CQUO&amp;BKKA&amp;\"Arial,Bold\"&amp;12&amp;B4419</oddHeader></headerFooter>")]
    [InlineData("<si><t>x</t></si>", "<headerFooter><evenFooter>&amp;LQUO&amp;KFF0000KKA4419</evenFooter></headerFooter>")]
    public void WorkbookTextIsReadAsShown(string shared, string sheetExtra)
    {
        byte[] input = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>", shared, sheetExtra: sheetExtra);
        Assert.NotEmpty(CheckOnly(input, Plan()));
        foreach (RedactionMatch match in (RedactionMatch[])[RedactionMatch.Literal(T), RedactionMatch.Pattern("QUOKKA[0-9]{4}")])
        {
            (byte[] output, RedactionReport report) = Redact(input, Plan(match));
            Assert.True(report.Verified, string.Join("; ", report.Survivors));
            string written = Written(output);
            Assert.DoesNotContain("QUO", written, StringComparison.Ordinal);
            Assert.DoesNotContain("KKA", written, StringComparison.Ordinal);
            Assert.DoesNotContain("4419", written, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void SlideTextInAlternateContentIsReadEachWay()
    {
        byte[] input = Attacks.Mutate(Torture.Pptx(), package =>
        {
            const string name = "/ppt/slides/slide1.xml";
            Packaging.IPackagePart part = package.FindPart(name)!;
            string xml = Encoding.UTF8.GetString(part.GetBytes().Span);
            string run(string text) => "<a:r><a:t>" + text + "</a:t></a:r>";
            string paragraph = "<a:p>" + run("QUO") + Ac(run("KKA"), run("KKA")) + run("4419") + "</a:p></p:txBody>";
            int at = xml.IndexOf("</p:txBody>", StringComparison.Ordinal);
            part.SetBytes(Encoding.UTF8.GetBytes(xml[..at] + paragraph + xml[(at + "</p:txBody>".Length)..]));
        });
        Assert.NotEmpty(CheckOnly(input, Plan()));
        (byte[] output, RedactionReport report) = Redact(input, Plan());
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        string written = Written(output);
        Assert.DoesNotContain("QUO|", written, StringComparison.Ordinal);
        Assert.DoesNotContain("KKA", written, StringComparison.Ordinal);
    }

    public static TheoryData<string, byte[]> Converted => new()
    {
        { "rtf-deleted", Encoding.ASCII.GetBytes("{\\rtf1\\ansi{\\*\\revtbl{a;}}\\pard QUO{\\deleted\\revauthdel0 zz}KKA4419\\par}") },
        { "rtf-inserted", Encoding.ASCII.GetBytes("{\\rtf1\\ansi{\\*\\revtbl{a;}}\\pard QUO{\\revised\\revauth0 zz}KKA4419\\par}") },
        { "rtf-hidden", Encoding.ASCII.GetBytes("{\\rtf1\\ansi\\pard QUO{\\v zz}KKA4419\\par}") },
        {
            "word-2003-xml", Encoding.UTF8.GetBytes("<?xml version=\"1.0\"?><w:wordDocument xmlns:w=\"http://schemas.microsoft.com/office/word/2003/wordml\" xmlns:aml=\"http://schemas.microsoft.com/aml/2001/core\"><w:body>"
                + "<w:p><w:r><w:t>QUO</w:t></w:r><aml:annotation aml:id=\"0\" w:type=\"Word.Deletion\" aml:author=\"a\" aml:createdate=\"2026-01-01T00:00:00Z\"><aml:content><w:r><w:delText>zz</w:delText></w:r></aml:content></aml:annotation>"
                + "<w:r><w:rPr><w:vanish/></w:rPr><w:t>yy</w:t></w:r><w:r><w:t>KKA4419</w:t></w:r></w:p></w:body></w:wordDocument>")
        },
    };

    [Theory]
    [MemberData(nameof(Converted))]
    public void ConvertedFormatsKeepTheirAlternativesAndAreReadTheSameWay(string name, byte[] input)
    {
        // The conversion keeps the deleted or hidden text apart, so without the readings the match would be missed.
        using (OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input)))
        {
            using var staged = new MemoryStream();
            file.SaveAs(staged, OfficeFormat.Docx);
            string before = Written(staged.ToArray());
            Assert.False(before.Contains(T, StringComparison.Ordinal), name + ": " + before);
            Assert.NotEmpty(CheckOnly(staged.ToArray(), Plan()));
        }

        (byte[] output, RedactionReport report) = Redact(input, Plan());
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        string written = Written(output);
        Assert.DoesNotContain("QUO|", written, StringComparison.Ordinal);
        Assert.DoesNotContain("KKA", written, StringComparison.Ordinal);
    }
}
