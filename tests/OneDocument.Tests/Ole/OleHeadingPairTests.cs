using System.Buffers.Binary;
using System.Text;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Ole;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Properties;

namespace RecursiveAI.OneDocument.Tests;

/// <summary>The heading pairs and titles of parts, whose strings Office writes unpadded ([MS-OSHARED] §2.3.3.1).</summary>
public class OleHeadingPairTests
{
    public enum Ending
    {
        LastUnrounded,
        LastRounded,
        ThenTitles,
        PaddingThenTitles,
    }

    // Every string length from 1 to 12, the property at each offset modulo four, one and two pairs, four endings, both string forms.
    [Theory]
    [InlineData(false, Ending.LastUnrounded)]
    [InlineData(false, Ending.LastRounded)]
    [InlineData(false, Ending.ThenTitles)]
    [InlineData(false, Ending.PaddingThenTitles)]
    [InlineData(true, Ending.LastUnrounded)]
    [InlineData(true, Ending.LastRounded)]
    [InlineData(true, Ending.ThenTitles)]
    [InlineData(true, Ending.PaddingThenTitles)]
    public void BothStringFormsAreReadAtEveryOffset(bool padded, Ending ending)
    {
        for (int length = 1; length <= 12; length++)
        {
            for (int offset = 0; offset < 4; offset++)
            {
                for (int pairs = 1; pairs <= 2; pairs++)
                {
                    string where = $"length {length}, offset {offset}, {pairs} pairs";
                    var headings = new List<(string, int)> { (new string('W', length), 2) };
                    if (pairs == 2)
                    {
                        headings.Add((new string('N', length), 1));
                    }

                    string[] titles = [.. Enumerable.Range(0, headings.Sum(h => h.Item2)).Select(i => new string((char)('a' + i), length + i))];
                    byte[] stream = Stream(headings, titles, padded, offset, ending);

                    using var package = new InMemoryPackage();
                    var target = new DocumentProperties(package);
                    var defects = new DefectCollection();
                    IReadOnlyList<string> lost = OleDocumentProperties.Read(default, stream, target, new OpenContext(defects: defects));

                    Assert.True(lost.Count == 0, where + ": " + string.Join("; ", lost));
                    Assert.True(defects.Count == 0, where);
                    Assert.Equal(string.Concat(headings.Select(h => h.Item1 + h.Item2)), target.Extended.FindElement("HeadingPairs").InnerText);
                    Assert.Equal(string.Concat(titles), target.Extended.FindElement("TitlesOfParts").InnerText);
                }
            }
        }
    }

    [Theory]
    [InlineData(3, 2)] // the counts add up to more than there are titles
    [InlineData(1, 2)] // and to fewer
    [InlineData(-1, 2)]
    public void ListsThatDisagreeAreLeftOutAndNamed(int count, int titles)
    {
        var doc = new OlePropertySet(OlePropertySets.DocumentSummaryInformationFormatId) { CodePage = 1252 };
        doc.Set(12, OlePropertyValue.FromVariantVector([OlePropertyValue.FromString("Worksheets"), OlePropertyValue.FromInt32(count)]));
        doc.Set(13, OlePropertyValue.FromStringVector([.. Enumerable.Range(1, titles).Select(i => "Sheet" + i)]));
        AssertLeftOut(doc);
    }

    [Fact]
    public void AHeadingWithoutACountIsLeftOutAndNamed()
    {
        var doc = new OlePropertySet(OlePropertySets.DocumentSummaryInformationFormatId) { CodePage = 1252 };
        doc.Set(12, OlePropertyValue.FromVariantVector([OlePropertyValue.FromString("Worksheets")]));
        doc.Set(13, OlePropertyValue.FromStringVector(["Sheet1"]));
        AssertLeftOut(doc);
    }

    [Fact]
    public void PackageListsThatDisagreeAreNotWrittenToTheStreams()
    {
        using var package = new InMemoryPackage();
        var target = new DocumentProperties(package);
        target.Extended.Company = "Example";
        target.Extended.SetStructured("HeadingPairs", "<{vt}:vector size=\"1\" baseType=\"variant\"><{vt}:variant><{vt}:lpstr>Worksheets</{vt}:lpstr></{vt}:variant></{vt}:vector>");
        target.Extended.SetStructured("TitlesOfParts", "<{vt}:vector size=\"1\" baseType=\"lpstr\"><{vt}:lpstr>Sheet1</{vt}:lpstr></{vt}:vector>");
        var lost = new List<string>();

        (_, byte[]? written) = OleDocumentProperties.CreateReporting(target, lost);

        OlePropertySet doc = OlePropertySets.Read(written!).Sets[0];
        Assert.Null(doc.Find(12));
        Assert.Null(doc.Find(13));
        Assert.Contains("do not agree", Assert.Single(lost));
    }

    private static void AssertLeftOut(OlePropertySet doc)
    {
        var all = new OlePropertySets();
        all.Add(doc);
        using var package = new InMemoryPackage();
        var target = new DocumentProperties(package);
        IReadOnlyList<string> lost = OleDocumentProperties.Read(default, all.ToArray(), target);
        Assert.Contains(lost, x => x.Contains("property 13 (document parts)"));
        Assert.True(target.Extended.FindElement("HeadingPairs").IsNull);
        Assert.True(target.Extended.FindElement("TitlesOfParts").IsNull);
    }

    [Theory]
    [InlineData(1252)]
    [InlineData(1200)]
    public void TwoHeadingsAreWrittenOneStraightAfterTheOther(int codePage)
    {
        // Odd lengths leave each count, and the heading after it, off a multiple of four.
        var doc = new OlePropertySet(OlePropertySets.DocumentSummaryInformationFormatId) { CodePage = codePage };
        doc.Set(12, OlePropertyValue.FromVariantVector([OlePropertyValue.FromString("Tabs"), OlePropertyValue.FromInt32(1), OlePropertyValue.FromString("Names"), OlePropertyValue.FromInt32(2)]));
        doc.Set(13, OlePropertyValue.FromStringVector(["S", "Block", "Rate"]));
        var all = new OlePropertySets();
        all.Add(doc);

        byte[] written = all.ToArray();

        Encoding encoding = codePage == 1200 ? Encoding.Unicode : Encoding.Latin1;
        byte[] Pair(string heading, int count) => [0x1E, 0, 0, 0, .. BitConverter.GetBytes(encoding.GetByteCount(heading + "\0")), .. encoding.GetBytes(heading + "\0"), 3, 0, 0, 0, .. BitConverter.GetBytes(count)];
        byte[] pairs = [0x0C, 0x10, 0, 0, 4, 0, 0, 0, .. Pair("Tabs", 1), .. Pair("Names", 2)];
        Assert.True(written.AsSpan().IndexOf(pairs) >= 0);
        using var package = new InMemoryPackage();
        var target = new DocumentProperties(package);
        Assert.Empty(OleDocumentProperties.Read(default, written, target));
        Assert.Equal("Tabs1Names2", target.Extended.FindElement("HeadingPairs").InnerText);
        Assert.Equal("SBlockRate", target.Extended.FindElement("TitlesOfParts").InnerText);
    }

    // Office's layout: type, two zero bytes, a byte count and the characters, with the next value straight after them.
    [Theory]
    [InlineData("Worksheets", 1252)]
    [InlineData("\u30b7\u30fc\u30c8", 1200)]
    public void TheListsAreWrittenWithoutPadding(string heading, int codePage)
    {
        var doc = new OlePropertySet(OlePropertySets.DocumentSummaryInformationFormatId) { CodePage = 1252 };
        doc.Set(12, OlePropertyValue.FromVariantVector([OlePropertyValue.FromString("Worksheets"), OlePropertyValue.FromInt32(2)]));
        doc.Set(13, OlePropertyValue.FromStringVector(["ab", "c"]));
        var all = new OlePropertySets();
        all.Add(doc);
        using var package = new InMemoryPackage();
        var target = new DocumentProperties(package);
        OleDocumentProperties.Read(default, all.ToArray(), target);
        target.Extended.SetStructured("HeadingPairs", "<{vt}:vector size=\"2\" baseType=\"variant\"><{vt}:variant><{vt}:lpstr>" + heading
            + "</{vt}:lpstr></{vt}:variant><{vt}:variant><{vt}:i4>2</{vt}:i4></{vt}:variant></{vt}:vector>");

        (_, byte[]? written) = OleDocumentProperties.Create(target);

        Assert.Equal(codePage, OlePropertySets.Read(written!).Sets[0].CodePage);
        Encoding encoding = codePage == 1200 ? Encoding.Unicode : Encoding.Latin1;
        byte[] text = encoding.GetBytes(heading + "\0");
        byte[] pair = [0x1E, 0, 0, 0, .. BitConverter.GetBytes(text.Length), .. text, 3, 0, 0, 0, 2, 0, 0, 0];
        Assert.True(written.AsSpan().IndexOf(pair) >= 0);
        byte[] ab = encoding.GetBytes("ab\0");
        byte[] c = encoding.GetBytes("c\0");
        byte[] parts = [0x1E, 0x10, 0, 0, 2, 0, 0, 0, .. BitConverter.GetBytes(ab.Length), .. ab, .. BitConverter.GetBytes(c.Length), .. c];
        Assert.True(written.AsSpan().IndexOf(parts) >= 0);
    }

    // A DocumentSummaryInformation stream built by hand, so that the reader is not tested against this library's writer.
    private static byte[] Stream(List<(string Heading, int Count)> headings, string[] titles, bool padded, int offset, Ending ending)
    {
        byte[] Text(string text)
        {
            byte[] bytes = [.. BitConverter.GetBytes(text.Length + 1), .. Encoding.Latin1.GetBytes(text), 0];
            return padded ? [.. bytes, .. new byte[(4 - (bytes.Length % 4)) % 4]] : bytes;
        }

        List<byte> pairs = [0x0C, 0x10, 0, 0, .. BitConverter.GetBytes(2 * headings.Count)];
        foreach ((string heading, int count) in headings)
        {
            pairs.AddRange([0x1E, 0, 0, 0, .. Text(heading), 3, 0, 0, 0, .. BitConverter.GetBytes(count)]);
        }

        List<byte> parts = [0x1E, 0x10, 0, 0, .. BitConverter.GetBytes(titles.Length)];
        foreach (string title in titles)
        {
            parts.AddRange(Text(title));
        }

        // The set: size, count, three (identifier, offset) pairs, the code page, then the two lists.
        const int First = 8 + (3 * 8) + 8;
        var body = new List<byte> { 2, 0, 0, 0, 0xE4, 0x04, 0, 0 };
        void MoveTo(int modulo)
        {
            while ((8 + (3 * 8) + body.Count) % 4 != modulo)
            {
                body.Add(0);
            }
        }

        int headingsAt;
        int titlesAt;
        if (ending is Ending.LastUnrounded or Ending.LastRounded)
        {
            titlesAt = First;
            body.AddRange(parts);
            MoveTo(offset);
            headingsAt = 8 + (3 * 8) + body.Count;
            body.AddRange(pairs);
            if (ending == Ending.LastRounded)
            {
                MoveTo(0);
            }
        }
        else
        {
            MoveTo(offset);
            headingsAt = 8 + (3 * 8) + body.Count;
            body.AddRange(pairs);
            if (ending == Ending.PaddingThenTitles)
            {
                MoveTo(0);
            }

            titlesAt = 8 + (3 * 8) + body.Count;
            body.AddRange(parts);
        }

        byte[] stream = new byte[48 + 8 + (3 * 8) + body.Count];
        Span<byte> s = stream;
        BinaryPrimitives.WriteUInt16LittleEndian(s, 0xFFFE);
        BinaryPrimitives.WriteInt32LittleEndian(s[24..], 1);
        OlePropertySets.DocumentSummaryInformationFormatId.TryWriteBytes(s[28..]);
        BinaryPrimitives.WriteInt32LittleEndian(s[44..], 48);
        int[] table = [stream.Length - 48, 3, 1, 8 + (3 * 8), 12, headingsAt, 13, titlesAt];
        for (int i = 0; i < table.Length; i++)
        {
            BinaryPrimitives.WriteInt32LittleEndian(s[(48 + (4 * i))..], table[i]);
        }

        body.CopyTo(stream, 48 + 8 + (3 * 8));
        return stream;
    }
}
