using System.Buffers.Binary;
using System.Text;

namespace RecursiveAI.OneDocument.Redaction;

// The strings an EMF or WMF picture draws as text, and whether it holds text in a form that cannot be read back: glyph numbers instead of
// characters, 8-bit characters of an unrecorded set, or another document inside a comment.
internal static class MetafileText
{
    private const int GlyphIndex = 0x10; // ETO_GLYPH_INDEX
    private const int NoRectangle = 0x100; // ETO_NO_RECT
    private const int SmallCharacters = 0x200; // ETO_SMALL_CHARS

    private static uint U32(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadUInt32LittleEndian(b[at..]);

    private static ushort U16(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadUInt16LittleEndian(b[at..]);

    // [MS-EMF]: records of a type and a size; [MS-EMFPLUS] for the records carried in comments.
    public static Pictures.Content Emf(ReadOnlySpan<byte> b, List<string> texts)
    {
        // The header may carry a description.
        if (b.Length >= 68 && U32(b, 4) >= 88 && U32(b, 60) > 0 && !Wide(b, (long)U32(b, 64), (long)U32(b, 60), texts))
        {
            return Pictures.Content.Unknown;
        }

        for (int at = 0; at + 8 <= b.Length;)
        {
            uint type = U32(b, at);
            uint size = U32(b, at + 4);
            if (size < 8 || size > b.Length - at)
            {
                return Pictures.Content.Unknown;
            }

            ReadOnlySpan<byte> record = b.Slice(at, (int)size);
            switch (type)
            {
                case 0x0E: // EMR_EOF
                    return Pictures.Content.None;
                case 0x53 or 0x54: // EMR_EXTTEXTOUTA and W: the text object starts at 36
                    if (record.Length < 56 || (U32(record, 52) & GlyphIndex) != 0
                        || !(type == 0x54 ? Wide(record, U32(record, 48), U32(record, 44), texts) : Narrow(record, U32(record, 48), U32(record, 44), texts)))
                    {
                        return Pictures.Content.Text;
                    }

                    break;
                case 0x6C: // EMR_SMALLTEXTOUT
                    if (record.Length < 36 || (U32(record, 20) & GlyphIndex) != 0)
                    {
                        return Pictures.Content.Text;
                    }

                    uint options = U32(record, 20);
                    int start = (options & NoRectangle) != 0 ? 36 : 52;
                    if (!((options & SmallCharacters) != 0 ? Narrow(record, start, U32(record, 16), texts) : Wide(record, start, U32(record, 16), texts)))
                    {
                        return Pictures.Content.Text;
                    }

                    break;
                case 0x60 or 0x61: // the poly text records
                    return Pictures.Content.Text;
                case 0x46 when size >= 16: // EMR_COMMENT
                    uint id = U32(record, 12);
                    if (id == 0x43494447) // public: groups only name what follows; the others embed other formats
                    {
                        uint kind = size >= 20 ? U32(record, 16) : 0;
                        if (kind == 2 && size >= 40)
                        {
                            if (U32(record, 36) > 0 && !Wide(record, 40, U32(record, 36), texts))
                            {
                                return Pictures.Content.Unknown;
                            }
                        }
                        else if (kind != 3)
                        {
                            return Pictures.Content.Unknown;
                        }
                    }
                    else if (id == 0x2B464D45 && Plus(record[16..], texts) is var plus and not Pictures.Content.None) // "EMF+"
                    {
                        return plus;
                    }

                    break;
            }

            at += (int)size;
        }

        return Pictures.Content.Unknown; // no end record
    }

    private static Pictures.Content Plus(ReadOnlySpan<byte> b, List<string> texts)
    {
        for (int at = 0; at + 12 <= b.Length;)
        {
            ushort type = U16(b, at);
            uint size = U32(b, at + 4);
            if (size < 12 || size > b.Length - at)
            {
                break;
            }

            ReadOnlySpan<byte> record = b.Slice(at, (int)size);
            if (type == 0x401C) // DrawString: brush, format, length, rectangle, characters
            {
                if (record.Length < 40 || !Wide(record, 40, U32(record, 20), texts))
                {
                    return Pictures.Content.Text;
                }
            }
            else if (type == 0x4036) // DrawDriverString: the glyphs are characters only with the character-map flag
            {
                if (record.Length < 28 || (U32(record, 16) & 1) == 0 || !Wide(record, 28, U32(record, 24), texts))
                {
                    return Pictures.Content.Text;
                }
            }

            at += (int)size;
        }

        return Pictures.Content.None;
    }

    // [MS-WMF]: records sized in words, after a header of nine words.
    public static Pictures.Content Wmf(ReadOnlySpan<byte> b, long limit, List<string> texts)
    {
        int at = b.Length > 22 && U32(b, 0) == 0x9AC6CDD7 ? 22 : 0;
        if (b.Length < at + 18 || U16(b, at) is not (1 or 2) || U16(b, at + 2) != 9)
        {
            return Pictures.Content.Unknown;
        }

        MemoryStream? enhanced = null;
        for (at += 18; at + 6 <= b.Length;)
        {
            uint words = U32(b, at);
            ushort function = U16(b, at + 4);
            if (function == 0)
            {
                // The enhanced metafile carried in escapes is the same picture, with strings of its own.
                return enhanced is null ? Pictures.Content.None : Emf(enhanced.ToArray(), texts);
            }

            if (words < 3 || words > (b.Length - at) / 2)
            {
                return Pictures.Content.Unknown;
            }

            ReadOnlySpan<byte> record = b.Slice(at, (int)words * 2);
            switch (function)
            {
                case 0x0521: // META_TEXTOUT: length, characters, position
                    if (record.Length < 8 || !Narrow(record, 8, U16(record, 6), texts))
                    {
                        return Pictures.Content.Text;
                    }

                    break;
                case 0x0A32: // META_EXTTEXTOUT: position, length, options, a rectangle when clipped or opaque, characters
                    if (record.Length < 14 || (U16(record, 12) & GlyphIndex) != 0
                        || !Narrow(record, (U16(record, 12) & 6) != 0 ? 22 : 14, U16(record, 10), texts))
                    {
                        return Pictures.Content.Text;
                    }

                    break;
                case 0x062F: // META_DRAWTEXT
                    return Pictures.Content.Text;
                case 0x0626 when record.Length >= 44 && U16(record, 6) == 0x000F && record[10..14].SequenceEqual("WMFC"u8):
                    uint length = U32(record, 32);
                    enhanced ??= new MemoryStream();
                    if (length > record.Length - 44 || enhanced.Length + length > limit)
                    {
                        return Pictures.Content.Unknown;
                    }

                    enhanced.Write(record.Slice(44, (int)length));
                    break;
            }

            at += record.Length;
        }

        return Pictures.Content.Unknown;
    }

    private static bool Wide(ReadOnlySpan<byte> record, long start, long count, List<string> texts)
    {
        if (start < 0 || count < 0 || start + (count * 2) > record.Length)
        {
            return false;
        }

        if (count > 0)
        {
            texts.Add(Encoding.Unicode.GetString(record.Slice((int)start, (int)count * 2)).TrimEnd('\0'));
        }

        return true;
    }

    // Plain ASCII only: which characters the other bytes are depends on a font's character set.
    private static bool Narrow(ReadOnlySpan<byte> record, long start, long count, List<string> texts)
    {
        if (start < 0 || count < 0 || start + count > record.Length)
        {
            return false;
        }

        ReadOnlySpan<byte> characters = record.Slice((int)start, (int)count);
        if (characters.ContainsAnyExceptInRange((byte)0, (byte)0x7F))
        {
            return false;
        }

        if (count > 0)
        {
            texts.Add(Encoding.ASCII.GetString(characters).TrimEnd('\0'));
        }

        return true;
    }
}
