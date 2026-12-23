using System.Buffers.Binary;
using System.Text;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Things ordinary documents hold that can be read, or cannot hold the text, and so leave the file verified; and the same things holding it.
public class OrdinaryFileTests
{
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

    private static RedactionReport Redact(byte[] input, string literal = "QUOKKA4419")
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal(literal));
        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        return file.Redact(plan, output);
    }

    private static string R(string text) => "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    private static string Field(string instruction, string result = "shown") =>
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">" + instruction + "</w:instrText></w:r>"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + R(result) + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string Nested(string before, string inner, string after) =>
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">" + before + "</w:instrText></w:r>" + Field(inner, "1")
        + "<w:r><w:instrText xml:space=\"preserve\">" + after + "</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + R("many") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    public static TheoryData<string> Harmless() =>
    [
        Field(" IF 1 = 1 \"yes\" \"no\" "),
        Field(" MERGEFIELD Line2 \\f \",\" "),
        Field(" MERGEFIELD Name \\b \"Dear \" \\* Upper "),
        Field(" SET Greeting \"Hello\" ", string.Empty),
        Field(" ASK Who \"Who is it?\" \\d \"nobody\" ", string.Empty),
        Field(" FILLIN \"Who is it?\" "),
        Field(" QUOTE \"a fixed line\" "),
        Field(" DATE \\@ \"d 'de' MMMM 'de' yyyy\" "),
        Field(" SKIPIF 1 = 2 ", string.Empty),
        R("There ") + Nested(" IF ", " PAGE ", " > 1 \"are\" \"is\" "),
    ];

    [Theory]
    [MemberData(nameof(Harmless))]
    public void AFieldThatCannotSpellTheTextLeavesTheFileVerified(string body)
    {
        RedactionReport report = Redact(Attacks.Docx("<w:p>" + body + "</w:p>"));
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
    }

    private static readonly string[] Spellers =
    [
        Field(" QUOTE \"QUO\" \"KKA4419\" "),
        Field(" QUOTE \"QUO\" ") + R("KKA4419"),
        R("QUOK") + Field(" IF 1 = 1 \"KA4419\" \"x\" "),
        R("QUO") + Field(" IF 1 = 1 \"\" \"x\" ") + R("KKA4419"),
        Field(" QUOTE \"QUO\" ") + Field(" QUOTE \"KKA4419\" "),
        Field(" MERGEFIELD a \\f \"KKA4419\" ", "QUO"),
        Field(" MERGEFIELD a \\b \"QUO\" ", string.Empty) + R("KKA4419"),
        Field(" SET x \"KKA4419\" ", string.Empty),
        Field(" DATE \\@ \"'QUO''KKA4419'\" "),
        R("QUOKKA") + Field(" QUOTE 44 ") + R("19"),
        Nested(" IF 1 = 1 \"QUO", " QUOTE \"KKA4419\" ", "\" \"\" "),
        Nested(" IF 1 = 1 \"QUO", " DOCPROPERTY x ", "\" \"\" "),
        Field(" QUOTE 81 \\* CardText "),
        Field(" SYMBOL 81 ") + R("UOKKA4419"),
    ];

    public static TheoryData<int> Spelling() => [.. Enumerable.Range(0, Spellers.Length)];

    [Theory]
    [MemberData(nameof(Spelling))]
    public void AFieldThatCouldSpellTheTextDoesNot(int which) =>
        Assert.False(Redact(Attacks.Docx("<w:p>" + Spellers[which] + "</w:p>")).Verified);

    private static byte[] Emf(string[] pieces, bool glyphs = false)
    {
        var data = new List<byte>();
        Record(1, new byte[80]);
        foreach (string piece in pieces)
        {
            var body = new byte[68 + (piece.Length * 2) + (piece.Length % 2 * 2)];
            BinaryPrimitives.WriteUInt32LittleEndian(body.AsSpan(36), (uint)piece.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(body.AsSpan(40), 76);
            BinaryPrimitives.WriteUInt32LittleEndian(body.AsSpan(44), glyphs ? 0x10u : 0u);
            Encoding.Unicode.GetBytes(piece, body.AsSpan(68));
            Record(0x54, body);
        }

        Record(14, new byte[12]);
        data[40] = 0x20;
        data[41] = (byte)'E';
        data[42] = (byte)'M';
        data[43] = (byte)'F';
        return [.. data];

        void Record(uint type, byte[] body)
        {
            data.AddRange(BitConverter.GetBytes(type));
            data.AddRange(BitConverter.GetBytes(8 + body.Length));
            data.AddRange(body);
        }
    }

    private static byte[] Picture(byte[] emf) => Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/image1.emf", "image/x-emf", emf));

    [Fact]
    public void TheStringsOfAMetafileAreRead()
    {
        RedactionReport harmless = Redact(Picture(Emf(["Sales ", "by region"])));
        Assert.True(harmless.Verified, string.Join("; ", harmless.Gaps));
        Assert.False(Redact(Picture(Emf(["QUOK", "KA4419"]))).Verified);
        Assert.False(Redact(Picture(Emf(["Sales"], glyphs: true))).Verified);
    }

    [Theory]
    [InlineData("Hello", true)]
    [InlineData("QUO<b></b>KKA4419", false)]
    [InlineData("QUOKKA4419", true)]
    public void CaptionsAreSearchedAsText(string cue, bool verified)
    {
        byte[] input = Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/caption1.vtt", "text/vtt", Encoding.UTF8.GetBytes("WEBVTT\n\n00:00.000 --> 00:01.000\n" + cue + "\n")));
        Assert.Equal(verified, Redact(input).Verified);
    }
}
