using System.Text;

namespace RecursiveAI.OneDocument.Documents.Tests;

/// <summary><see cref="OfficeLimits.MaxRecursionDepth"/> bounds the groups of an RTF file.</summary>
public sealed class RtfLimitTests
{
    static RtfLimitTests() => DocumentFormats.Register(Formats.FormatRegistry.Default);

    // Groups nested to the given depth, the outermost included.
    private static byte[] Nested(int depth, string open = "{", string lead = "") =>
        Encoding.ASCII.GetBytes("{\\rtf1 " + lead + string.Concat(Enumerable.Repeat(open, depth - 1)) + "deep" + new string('}', depth - 1) + "\\par}");

    private static OpenContext Limit(int depth) => new(new OfficeLimits { MaxRecursionDepth = depth });

    private static string Text(byte[] rtf, OpenContext? context = null)
    {
        using Document d = Document.Open(new MemoryStream(rtf), context);
        return d.ExtractText();
    }

    [Theory]
    [InlineData(4, null, false)]
    [InlineData(256, null, false)]
    [InlineData(257, null, true)]
    [InlineData(8, 8, false)]
    [InlineData(9, 8, true)]
    [InlineData(600, 600, false)]
    [InlineData(1000, 100000, false)]
    [InlineData(1001, 100000, true)]
    public void TheCallersLimitHolds(int depth, int? limit, bool refused)
    {
        byte[] rtf = Nested(depth);
        OpenContext? context = limit is { } n ? Limit(n) : null;
        if (!refused)
        {
            Assert.Contains("deep", Text(rtf, context), StringComparison.Ordinal);
            return;
        }

        OfficeLimitException e = Assert.Throws<OfficeLimitException>(() => Text(rtf, context));
        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        Assert.Equal(Math.Min(limit ?? 256, 1000), e.Limit);
    }

    [Fact]
    public void ExtractingTextFromAFileKeepsTheLimit()
    {
        string path = Path.Combine(Path.GetTempPath(), "rtf-depth-" + Guid.NewGuid().ToString("N") + ".rtf");
        File.WriteAllBytes(path, Nested(20));
        try
        {
            Assert.Throws<OfficeLimitException>(() => Office.ExtractText(path, Limit(8)));
        }
        finally
        {
            File.Delete(path);
        }
    }

    // Each kind of group the importer descends into, at the highest depth there is, on a small thread: an answer or the typed exception.
    [Theory]
    [InlineData("{", "")]
    [InlineData("{\\b ", "")]
    [InlineData("{\\mr ", "{\\mmath ")]
    [InlineData("{\\shptxt ", "")]
    [InlineData("{", "{\\fonttbl ")]
    [InlineData("{\\ud ", "")]
    public void ARaisedLimitCannotExhaustTheStack(string open, string lead)
    {
        byte[] rtf = Nested(999, open, lead);
        if (lead.Length > 0)
        {
            rtf = [.. rtf.AsSpan(0, rtf.Length - 1), (byte)'}', (byte)'}'];
        }

        foreach (int stack in new[] { 192 * 1024, 1024 * 1024, 16 * 1024 * 1024 })
        {
            Exception? failed = null;
            var thread = new Thread(() => failed = Record.Exception(() => Text(rtf, Limit(int.MaxValue))), stack);
            thread.Start();
            thread.Join();

            Assert.True(failed is null or OfficeException, failed?.ToString());
        }
    }
}
