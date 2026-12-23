using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// The final check by itself: it is given only the written bytes, so these tests plant text in files and expect every place of it to be
// found or named.
public sealed class FinalCheckTests
{
    private const string Term = "Plovdiv-88213";

    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private static RedactionReport Check(byte[] package, params RedactionMatch[] matches)
    {
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(package, matches.Length > 0 ? matches : [RedactionMatch.Literal(Term)], new CheckTerms.Removed(), OfficeLimits.Default, report, default);
        return report;
    }

    private static List<(string Name, byte[] Data)> Entries(byte[] zip)
    {
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        var list = new List<(string, byte[])>();
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            using var buffer = new MemoryStream();
            using (Stream s = entry.Open())
            {
                s.CopyTo(buffer);
            }

            list.Add((entry.FullName, buffer.ToArray()));
        }

        return list;
    }

    private static byte[] Zip(IEnumerable<(string Name, byte[] Data)> entries)
    {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach ((string name, byte[] data) in entries)
            {
                using Stream s = archive.CreateEntry(name).Open();
                s.Write(data);
            }
        }

        return buffer.ToArray();
    }

    public static TheoryData<string> Kinds() => new() { "docx", "xlsx", "pptx" };

    private static byte[] Generated(string kind) => kind switch { "docx" => Torture.Docx(), "xlsx" => Torture.Xlsx(), _ => Torture.Pptx() };

    // Every attribute, the text of every element, a comment in every part and every part's name.
    [Theory]
    [MemberData(nameof(Kinds))]
    public void TextPlantedAnywhereIsFoundOrNamed(string kind)
    {
        List<(string Name, byte[] Data)> entries = Entries(Generated(kind));
        var missed = new List<string>();
        int places = 0;
        for (int i = 0; i < entries.Count; i++)
        {
            (string name, byte[] data) = entries[i];
            if (data.Length == 0 || data.AsSpan().IndexOf((byte)'<') is not (0 or 3))
            {
                continue;
            }

            XDocument original = XDocument.Parse(Encoding.UTF8.GetString(data).TrimStart('\uFEFF'), LoadOptions.PreserveWhitespace);
            int elements = original.Descendants().Count();
            for (int e = 0; e < elements; e++)
            {
                XElement element = original.Descendants().ElementAt(e);
                int attributes = element.Attributes().Count();

                // -1 is the element's text, -2 a comment inside it.
                for (int a = -2; a < attributes; a++)
                {
                    var copy = new XDocument(original);
                    XElement target = copy.Descendants().ElementAt(e);
                    if (a == -2)
                    {
                        target.Add(new XComment(Term));
                    }
                    else if (a == -1)
                    {
                        target.Add(new XText(Term));
                    }
                    else
                    {
                        XAttribute attribute = target.Attributes().ElementAt(a);
                        if (attribute.IsNamespaceDeclaration || attribute.Name.Namespace == XNamespace.Xml)
                        {
                            continue;
                        }

                        attribute.Value = Term;
                    }

                    places++;
                    var changed = new List<(string, byte[])>(entries) { [i] = (name, Encoding.UTF8.GetBytes(copy.ToString(SaveOptions.DisableFormatting))) };
                    if (Check(Zip(changed)).Verified)
                    {
                        missed.Add($"{name}: <{element.Name.LocalName}> {(a == -2 ? "comment" : a == -1 ? "text" : element.Attributes().ElementAt(a).Name.LocalName)}");
                    }
                }
            }
        }

        Assert.True(places > 100);
        Assert.Empty(missed);
    }

    [Theory]
    [MemberData(nameof(Kinds))]
    public void APartOrANestedPackageHoldingTheTextIsFoundOrNamed(string kind)
    {
        List<(string Name, byte[] Data)> entries = Entries(Generated(kind));
        byte[] text = Encoding.UTF8.GetBytes(Term);
        byte[] inner = Zip([("a.xml", Encoding.UTF8.GetBytes("<a xmlns=\"urn:x\">" + Term + "</a>"))]);
        byte[] deep = Zip([("b.zip", Zip([("c.zip", inner)]))]);
        using var gzip = new MemoryStream();
        using (var g = new GZipStream(gzip, CompressionLevel.Optimal, leaveOpen: true))
        {
            g.Write(text);
        }

        (string, byte[])[] planted =
        [
            ("extra/notes.txt", text),
            ("extra/" + Term + ".bin", [1, 2, 3]),
            ("extra/utf16.bin", Encoding.Unicode.GetBytes(Term)),
            ("extra/utf16be.bin", [7, .. Encoding.BigEndianUnicode.GetBytes(Term)]),
            ("extra/inner.zip", inner),
            ("extra/deep.zip", deep),
            ("extra/data.gz", gzip.ToArray()),
            ("extra/base64.xml", Encoding.UTF8.GetBytes("<a>" + Convert.ToBase64String(inner) + "</a>")),
            ("extra/split.xml", Encoding.UTF8.GetBytes("<a><!---->Plov<![CDATA[div-]]>&#56;8213</a>")),
        ];
        foreach ((string name, byte[] data) in planted)
        {
            Assert.False(Check(Zip([.. entries, (name, data)])).Verified, name);
        }
    }

    private static byte[] Word(string body, Action<PackageBuilder>? extra = null) => Attacks.Docx(body, extra);

    private static string Run(string text) => "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    [Fact]
    public void OrdinaryContentWithoutTheTextVerifies()
    {
        RedactionReport report = Check(Word("<w:p>" + Run("Nothing to see") + "<w:r><w:tab/><w:br/></w:r></w:p><w:tbl><w:tr><w:tc><w:p>" + Run("cell") + "</w:p></w:tc></w:tr></w:tbl>"));
        Assert.True(report.Verified, string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors));
    }

    [Theory]
    [InlineData("<w:p><w:r><w:t>Plovdiv</w:t></w:r><w:r><w:noBreakHyphen/><w:t>88213</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:t>Plov\u00ADdiv\u201188213</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:t>Plovdiv\u201388\u200B213</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:t>Plovdiv-88</w:t></w:r><w:del w:id=\"1\" w:author=\"a\"><w:r><w:delText>zz</w:delText></w:r></w:del><w:r><w:t>213</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:t>Plovdiv-88</w:t></w:r></w:p><w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>")]
    [InlineData("<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:t>Plovdiv-88</w:t></w:r></w:p><w:p><w:r><w:t>213</w:t></w:r></w:p>")]
    public void TextReadAcrossMarkupIsFound(string body)
    {
        RedactionReport report = Check(Word(body));
        bool whole = !body.EndsWith("<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>", StringComparison.Ordinal);
        Assert.Equal(!whole, report.Verified);
    }

    [Theory]
    [InlineData("\u201CPlovdiv\u201D \u2019s\u00A0x", "\"Plovdiv\" 's x")]
    [InlineData("O'Brien", "O\u2019Brien")]
    public void QuotesAndSpacesOfEveryKindAreTheSameInLiteralText(string stored, string term) =>
        Assert.False(Check(Word("<w:p>" + Run(stored) + "</w:p>"), RedactionMatch.Literal(term)).Verified);

    [Fact]
    public void PatternsStayExact() =>
        Assert.True(Check(Word("<w:p>" + Run("O\u2019Brien") + "</w:p>"), RedactionMatch.Pattern("O'Brien")).Verified);

    [Theory]
    [InlineData("<w:p><w:r><w:t>a</w:t></w:r><w:shown w:val=\"b\"/></w:p>", "<shown> in a paragraph")]
    [InlineData("<w:p><w:r><w:glyph w:code=\"41\"/></w:r></w:p>", "<glyph> in a run")]
    [InlineData("<w:p><w:r><w:rPr><w:reversed/></w:rPr><w:t>a</w:t></w:r></w:p>", "run property <reversed>")]
    [InlineData("<w:p><w:bdo w:val=\"rtl\"><w:r><w:t>31288-vidvolP</w:t></w:r></w:bdo></w:p>", "other direction")]
    [InlineData("<w:p><w:fldSimple w:instr=\" EQ \\o(a,b) \"><w:r><w:t>a</w:t></w:r></w:fldSimple></w:p>", "a field of a type")]
    [InlineData("<w:p><w:fldSimple w:instr=\" =1 \\# 'Plovdiv'0 \"><w:r><w:t>a</w:t></w:r></w:fldSimple></w:p>", "writes words")]
    [InlineData("<w:p><x:thing xmlns:x=\"urn:x\"/></w:p>", "<thing> in a paragraph")]
    public void MarkupThatIsNotKnownToBeHarmlessIsNamed(string body, string named)
    {
        RedactionReport report = Check(Word(body));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, g => g.Code == "redaction.unrecognised" && g.Location.Contains(named, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("/word/media/a.bin", "application/octet-stream", "not anything")]
    [InlineData("/word/c.rtf", "application/rtf", "{\\rtf1 text}")]
    [InlineData("/word/c.html", "text/html", "<html><body>text</body></html>")]
    public void APartThatCannotBeReadIsNamed(string name, string type, string content)
    {
        RedactionReport report = Check(Word("<w:p/>", b => b.Add(name, type, content).Rel("/word/document.xml", "rId2", "aFChunk", name["/word/".Length..])));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, g => g.Code == "redaction.unrecognised" && g.Location.Contains(name, StringComparison.Ordinal));
    }

    [Fact]
    public void ADamagedFileIsNotVerifiedAndThrowsNothing()
    {
        byte[] whole = Word("<w:p>" + Run("text") + "</w:p>");
        for (int length = 0; length < whole.Length; length += 37)
        {
            Assert.False(Check(whole[..length]).Verified);
        }

        for (int at = 30; at < whole.Length; at += 53)
        {
            byte[] bad = [.. whole];
            bad[at] ^= 0x5A;
            _ = Check(bad);
        }
    }

    private static (byte[] Output, RedactionReport Report) Redact(byte[] input, RedactionRegion region)
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(region);
        using var output = new MemoryStream();
        using Documents.Document doc = Documents.Document.Open(new MemoryStream(input));
        RedactionReport report = doc.Redact(plan, output);
        return (output.ToArray(), report);
    }

    [Fact]
    public void ARegionThatRemovesNothingIsNotVerified()
    {
        byte[] input = Word("<w:p/><w:p>" + Run("text") + "</w:p>");
        foreach (var region in new[] { new ParagraphRegion(0, 0), new ParagraphRegion(1, 7) })
        {
            (_, RedactionReport report) = Redact(input, region);
            Assert.False(report.Verified);
            Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-empty");
        }
    }

    [Fact]
    public void ACopyOfRemovedTextOutsideOrdinaryContentIsNotVerified()
    {
        byte[] input = Word("<w:p>" + Run(Term) + "</w:p>", b => b.Add("/customXml/item1.xml", "application/xml", "<a><b>" + Term + "</b></a>").Rel("/word/document.xml", "rId2", "customXml", "../customXml/item1.xml"));
        (_, RedactionReport report) = Redact(input, new ParagraphRegion(0, 0));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-text-remains" && g.Location == "/customXml/item1.xml");
    }

    [Fact]
    public void TheSameTextInAnotherParagraphIsListedAndNotVerified()
    {
        byte[] input = Word("<w:p>" + Run(Term) + "</w:p><w:p>" + Run(Term) + "</w:p>");
        (_, RedactionReport report) = Redact(input, new ParagraphRegion(0, 0));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-copy");
    }
}
