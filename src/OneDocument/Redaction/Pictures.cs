using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;

namespace RecursiveAI.OneDocument.Redaction;

// Pictures, sound and video are not read for what they show. What they hold as text (vector text records, metadata) is another matter:
// it is searched, or the file that holds it is not verified.
internal static class Pictures
{
    public enum Content
    {
        None, // nothing to read in it as text
        Text, // holds text that cannot be read back as its reader would see it
        Unknown, // a form this cannot tell about
    }

    // Looks at a picture that is not XML; the strings a metafile draws are added to the list, to be searched.
    public static Content Inspect(byte[] bytes, long limit, List<string> texts)
    {
        if (bytes.Length > 2 && bytes[0] == 0x1F && bytes[1] == 0x8B)
        {
            try
            {
                using var z = new GZipStream(new MemoryStream(bytes), CompressionMode.Decompress);
                using var ms = new MemoryStream();
                var buffer = new byte[8192];
                int n;
                while ((n = z.Read(buffer, 0, buffer.Length)) > 0)
                {
                    ms.Write(buffer, 0, n);
                    if (ms.Length > limit)
                    {
                        return Content.Unknown;
                    }
                }

                byte[] inner = ms.ToArray();
                return inner.Length > 2 && inner[0] == 0x1F && inner[1] == 0x8B ? Content.Unknown : Inspect(inner, limit, texts);
            }
            catch (InvalidDataException)
            {
                return Content.Unknown;
            }
        }

        ReadOnlySpan<byte> b = bytes;
        if (b.StartsWith((ReadOnlySpan<byte>)[0x89, 0x50, 0x4E, 0x47]) || b.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xD8, 0xFF]) || b.StartsWith("GIF8"u8) || b.StartsWith("BM"u8)
            || b.StartsWith((ReadOnlySpan<byte>)[0x49, 0x49, 0x2A, 0x00]) || b.StartsWith((ReadOnlySpan<byte>)[0x4D, 0x4D, 0x00, 0x2A]) || b.StartsWith((ReadOnlySpan<byte>)[0x49, 0x49, 0xBC])
            || (b.Length > 12 && b.StartsWith("RIFF"u8) && b[8..12].SequenceEqual("WEBP"u8))
            || (b.Length > 12 && b[4..8].SequenceEqual("ftyp"u8)))
        {
            return Content.None;
        }

        // [MS-EMF] 2.3.4.2: the header record is type 1 and carries the signature " EMF" at offset 40.
        if (b.Length > 44 && U32(b, 0) == 1 && U32(b, 40) == 0x464D4520)
        {
            return MetafileText.Emf(b, texts);
        }

        return MetafileText.Wmf(b, limit, texts);
    }

    private static uint U32(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadUInt32LittleEndian(b[at..]);

    // The metadata of a picture as text, in the ways it may be encoded, for a search with every match.
    public static IEnumerable<string> Metadata(byte[] bytes)
    {
        foreach ((int start, int length) in MetadataRanges(bytes))
        {
            string latin = Encoding.Latin1.GetString(bytes, start, length);
            yield return latin;
            string utf8 = Encoding.UTF8.GetString(bytes, start, length);
            yield return utf8;
            if (utf8.Contains('&', StringComparison.Ordinal))
            {
                yield return System.Net.WebUtility.HtmlDecode(utf8); // XMP is XML
            }

            for (int shift = 0; shift < 2 && length - shift >= 2; shift++)
            {
                yield return Encoding.Unicode.GetString(bytes, start + shift, (length - shift) & ~1);
                yield return Encoding.BigEndianUnicode.GetString(bytes, start + shift, (length - shift) & ~1);
            }
        }
    }

    private static List<(int Start, int Length)> MetadataRanges(byte[] bytes)
    {
        var ranges = new List<(int, int)>();
        ReadOnlySpan<byte> b = bytes;
        if (b.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xD8]))
        {
            // JPEG marker segments up to the scan: APP1 to APP15 (Exif, XMP, IPTC) and comments.
            for (int at = 2; at + 4 <= b.Length && b[at] == 0xFF && b[at + 1] != 0xDA;)
            {
                int length = Math.Min(BinaryPrimitives.ReadUInt16BigEndian(b[(at + 2)..]), b.Length - at - 2);
                if (b[at + 1] is (>= 0xE1 and <= 0xEF) or 0xFE && length > 2)
                {
                    ranges.Add((at + 4, length - 2));
                }

                at += 2 + Math.Max(length, 2);
            }
        }
        else if (b.StartsWith((ReadOnlySpan<byte>)[0x89, 0x50, 0x4E, 0x47]))
        {
            for (int at = 8; at + 12 <= b.Length;)
            {
                uint length = BinaryPrimitives.ReadUInt32BigEndian(b[at..]);
                if (length > b.Length - at - 12)
                {
                    break;
                }

                ReadOnlySpan<byte> type = b.Slice(at + 4, 4);
                if (type.SequenceEqual("tEXt"u8) || type.SequenceEqual("eXIf"u8) || type.SequenceEqual("iTXt"u8))
                {
                    ranges.Add((at + 8, (int)length));
                }

                at += 12 + (int)length;
            }
        }
        else if (b.Length > 12 && b.StartsWith("RIFF"u8))
        {
            for (int at = 12; at + 8 <= b.Length;)
            {
                int length = (int)Math.Min(U32(b, at + 4), (uint)(b.Length - at - 8));
                ReadOnlySpan<byte> type = b.Slice(at, 4);
                if (type.SequenceEqual("EXIF"u8) || type.SequenceEqual("XMP "u8))
                {
                    ranges.Add((at + 8, length));
                }

                at += 8 + length + (length & 1);
            }
        }
        else if (b.StartsWith("GIF8"u8) || b.StartsWith((ReadOnlySpan<byte>)[0x49, 0x49, 0x2A, 0x00]) || b.StartsWith((ReadOnlySpan<byte>)[0x4D, 0x4D, 0x00, 0x2A]))
        {
            ranges.Add((0, b.Length)); // their text blocks and tags can sit anywhere
        }

        return ranges;
    }
}
