using System.Linq;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;

namespace RecursiveAI.OneDocument.Redaction.Check;

// Pictures, metafiles and fonts: the text in them that is not pixels. Each method returns what it could not read, or null.
internal static class CheckBinary
{
    internal enum Kind
    {
        Unknown,
        Zip,
        Compound,
        Gzip,
        Png,
        Jpeg,
        Gif,
        Bmp,
        Tiff,
        Webp,
        Icon,
        JpegXr,
        Media,
        Emf,
        Wmf,
        Font,
    }

    public const string Damaged = "a damaged picture";

    public const string AfterPicture = "data after the end of a picture";

    public static Kind Sniff(ReadOnlySpan<byte> d)
    {
        static bool At(ReadOnlySpan<byte> d, int at, ReadOnlySpan<byte> magic) => d.Length >= at + magic.Length && d.Slice(at, magic.Length).SequenceEqual(magic);
        if (CheckZip.IsZip(d))
        {
            return Kind.Zip;
        }

        if (At(d, 0, [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]))
        {
            return Kind.Compound;
        }

        if (At(d, 0, [0x1F, 0x8B, 0x08]))
        {
            return Kind.Gzip;
        }

        if (At(d, 0, [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]))
        {
            return Kind.Png;
        }

        if (At(d, 0, [0xFF, 0xD8, 0xFF]))
        {
            return Kind.Jpeg;
        }

        if (At(d, 0, "GIF87a"u8) || At(d, 0, "GIF89a"u8))
        {
            return Kind.Gif;
        }

        if (At(d, 0, "BM"u8) && d.Length > 26)
        {
            return Kind.Bmp;
        }

        if (At(d, 0, [0x49, 0x49, 0x2A, 0x00]) || At(d, 0, [0x4D, 0x4D, 0x00, 0x2A]))
        {
            return Kind.Tiff;
        }

        if (At(d, 0, [0x49, 0x49, 0xBC]))
        {
            return Kind.JpegXr;
        }

        if (At(d, 0, "RIFF"u8))
        {
            return At(d, 8, "WEBP"u8) ? Kind.Webp : At(d, 8, "WAVE"u8) || At(d, 8, "AVI "u8) || At(d, 8, "RMID"u8) ? Kind.Media : Kind.Unknown;
        }

        if (At(d, 0, [0x00, 0x00, 0x01, 0x00]) && d.Length > 22 && d[4] is > 0 and < 64 && d[5] == 0 && d[9] == 0)
        {
            return Kind.Icon;
        }

        if (At(d, 0, "ID3"u8) || At(d, 0, [0xFF, 0xFB]) || At(d, 0, [0xFF, 0xF3]) || At(d, 4, "ftyp"u8) || At(d, 0, "OggS"u8) || At(d, 0, "fLaC"u8)
            || At(d, 0, [0x30, 0x26, 0xB2, 0x75]) || At(d, 0, [0x00, 0x00, 0x01, 0xBA]) || At(d, 0, "MThd"u8) || At(d, 0, [0x1A, 0x45, 0xDF, 0xA3])
            || (At(d, 0, "FORM"u8) && At(d, 8, "AIF"u8)))
        {
            return Kind.Media;
        }

        if (At(d, 0, [0x01, 0x00, 0x00, 0x00]) && At(d, 40, " EMF"u8))
        {
            return Kind.Emf;
        }

        if (At(d, 0, [0xD7, 0xCD, 0xC6, 0x9A]) || At(d, 0, [0x01, 0x00, 0x09, 0x00]) || At(d, 0, [0x02, 0x00, 0x09, 0x00]))
        {
            return Kind.Wmf;
        }

        return At(d, 0, [0x00, 0x01, 0x00, 0x00]) || At(d, 0, "OTTO"u8) || At(d, 0, "ttcf"u8) ? Kind.Font : Kind.Unknown;
    }

    // The stream a packaged file is carried in, as files show it ([MS-OLEDS] 2.3.6 leaves the content to the object's program): a size,
    // a flag word, a label and a path, a type word, a temporary path with its length, then the file's length and bytes.
    public static bool PackagedFile(byte[] data, out string label, out byte[] file)
    {
        label = string.Empty;
        file = [];
        if (data.Length < 16 || BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(4)) != 2)
        {
            return false;
        }

        int end = Array.IndexOf(data, (byte)0, 6);
        if (end < 0)
        {
            return false;
        }

        label = Encoding.Latin1.GetString(data, 6, end - 6);
        int path = Array.IndexOf(data, (byte)0, end + 1);
        long at = path + 1L + 4;
        if (path < 0 || at + 4 > data.Length)
        {
            return false;
        }

        at += 4 + (long)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan((int)at));
        if (at + 4 > data.Length)
        {
            return false;
        }

        long length = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan((int)at));
        if (length > data.Length - at - 4)
        {
            return false;
        }

        file = data.AsSpan((int)at + 4, (int)length).ToArray();
        return true;
    }

    // [MS-OLEDS] 2.2.1 OLEPresentationStream, the cached picture of an embedded object. picture is null for a bitmap, which holds no text
    // to read; a metafile is given the header its own format needs.
    public static bool Presented(byte[] data, out byte[]? picture)
    {
        picture = null;
        ReadOnlySpan<byte> d = data;
        if (d.Length < 40 || BinaryPrimitives.ReadUInt32LittleEndian(d) is not (0xFFFFFFFF or 0xFFFFFFFE))
        {
            return false;
        }

        uint format = BinaryPrimitives.ReadUInt32LittleEndian(d[4..]);
        long device = BinaryPrimitives.ReadUInt32LittleEndian(d[8..]);
        long at = 12 + Math.Max(0, device - 4) + 24;
        if (at + 4 > d.Length)
        {
            return false;
        }

        long size = BinaryPrimitives.ReadUInt32LittleEndian(d[(int)at..]);
        if (at + 4 + size > d.Length)
        {
            return false;
        }

        if (format is 3 or 14)
        {
            byte[] held = data.AsSpan((int)at + 4, (int)size).ToArray();
            picture = format == 3 ? [0xD7, 0xCD, 0xC6, 0x9A, .. new byte[18], .. held] : held;
        }

        return format is 2 or 3 or 8 or 14;
    }

    private static int BigEndian(ReadOnlySpan<byte> d, int at) => BinaryPrimitives.ReadInt32BigEndian(d[at..]);

    private static int Little(ReadOnlySpan<byte> d, int at) => BinaryPrimitives.ReadInt32LittleEndian(d[at..]);

    private static int Little16(ReadOnlySpan<byte> d, int at) => BinaryPrimitives.ReadUInt16LittleEndian(d[at..]);

    public static byte[]? Inflate(ReadOnlySpan<byte> data, bool zlib, long limit)
    {
        try
        {
            using Stream source = new MemoryStream(data.ToArray());
            using Stream inflate = zlib ? new ZLibStream(source, CompressionMode.Decompress) : new GZipStream(source, CompressionMode.Decompress);
            using var result = new MemoryStream();
            byte[] buffer = new byte[65536];
            int read;
            while ((read = inflate.Read(buffer)) > 0)
            {
                if (result.Length + read > limit)
                {
                    return null;
                }

                result.Write(buffer, 0, read);
            }

            return result.ToArray();
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    // search is given every block of metadata as bytes.
    public static string? Picture(Kind kind, byte[] data, long limit, Action<ReadOnlyMemory<byte>> search, out int tail)
    {
        tail = 0;
        ReadOnlySpan<byte> d = data;
        switch (kind)
        {
            case Kind.Png:
                {
                    int at = 8;
                    while (at + 12 <= d.Length)
                    {
                        int length = BigEndian(d, at);
                        if (length < 0 || length > d.Length - at - 12)
                        {
                            return Damaged;
                        }

                        ReadOnlySpan<byte> type = d.Slice(at + 4, 4);
                        ReadOnlySpan<byte> body = d.Slice(at + 8, length);
                        if (type.SequenceEqual("zTXt"u8) || type.SequenceEqual("iTXt"u8) || type.SequenceEqual("iCCP"u8))
                        {
                            search(data.AsMemory(at + 8, length));
                            int zero = body.IndexOf((byte)0);
                            if (zero >= 0)
                            {
                                ReadOnlySpan<byte> rest = body[(zero + 1)..];
                                if (type.SequenceEqual("iTXt"u8))
                                {
                                    bool compressed = rest.Length > 2 && rest[0] != 0;
                                    rest = rest.Length > 2 ? rest[2..] : default;
                                    for (int skip = 0; skip < 2 && rest.IndexOf((byte)0) is >= 0 and int z; skip++)
                                    {
                                        rest = rest[(z + 1)..];
                                    }

                                    if (!compressed)
                                    {
                                        rest = default;
                                    }
                                }
                                else
                                {
                                    rest = rest.Length > 1 ? rest[1..] : default;
                                }

                                if (rest.Length > 0)
                                {
                                    if (Inflate(rest, zlib: true, limit) is not { } text)
                                    {
                                        return "compressed picture metadata that cannot be read";
                                    }

                                    search(text);
                                }
                            }
                        }
                        else if (!(type.SequenceEqual("IDAT"u8) || type.SequenceEqual("IHDR"u8) || type.SequenceEqual("PLTE"u8) || type.SequenceEqual("fdAT"u8)))
                        {
                            search(data.AsMemory(at + 8, length));
                        }

                        at += 12 + length;
                        if (type.SequenceEqual("IEND"u8))
                        {
                            return Trailing(data, tail = at);
                        }
                    }

                    return at == d.Length ? null : Damaged;
                }

            case Kind.Jpeg:
                {
                    int at = 2;
                    while (at + 4 <= d.Length)
                    {
                        if (d[at] != 0xFF)
                        {
                            return Damaged;
                        }

                        byte marker = d[at + 1];
                        if (marker == 0xFF)
                        {
                            at++;
                            continue;
                        }

                        if (marker == 0xD9)
                        {
                            return Trailing(data, tail = at + 2);
                        }

                        if (marker is 0x01 or (>= 0xD0 and <= 0xD8))
                        {
                            at += 2;
                            continue;
                        }

                        int length = BinaryPrimitives.ReadUInt16BigEndian(d[(at + 2)..]);
                        if (length < 2 || at + 2 + length > d.Length)
                        {
                            return Damaged;
                        }

                        if (marker is (>= 0xE0 and <= 0xEF) or 0xFE)
                        {
                            search(data.AsMemory(at + 4, length - 2));
                        }

                        at += 2 + length;
                        if (marker == 0xDA)
                        {
                            // The compressed scan runs to the next marker that is not a restart or a stuffed byte.
                            while (at + 1 < d.Length && !(d[at] == 0xFF && d[at + 1] is not (0x00 or 0xFF or (>= 0xD0 and <= 0xD7))))
                            {
                                at++;
                            }
                        }
                    }

                    return Damaged;
                }

            case Kind.Gif:
                {
                    int at = 13 + ((d[10] & 0x80) != 0 ? 3 << ((d[10] & 7) + 1) : 0);
                    var block = new MemoryStream();
                    while (at < d.Length)
                    {
                        byte introducer = d[at++];
                        if (introducer == 0x3B)
                        {
                            return Trailing(data, tail = at);
                        }

                        bool text = introducer == 0x21;
                        if (text)
                        {
                            at++;
                        }
                        else if (introducer == 0x2C)
                        {
                            int packed = d[at + 8];
                            at += 9 + ((packed & 0x80) != 0 ? 3 << ((packed & 7) + 1) : 0) + 1;
                        }
                        else
                        {
                            return Damaged;
                        }

                        block.SetLength(0);
                        while (d[at] != 0)
                        {
                            if (text)
                            {
                                block.Write(d.Slice(at + 1, d[at]));
                            }

                            at += d[at] + 1;
                        }

                        at++;
                        if (text)
                        {
                            search(block.ToArray());
                        }
                    }

                    return Damaged;
                }

            case Kind.Tiff:
                return Tiff(data, search);
            case Kind.Bmp:
                {
                    // Pixels only, apart from anything appended after the size the header gives.
                    int size = Little(d, 2);
                    return size > 0 && size < d.Length ? Trailing(data, tail = size) : null;
                }

            case Kind.Webp:
                {
                    for (int at = 12; at + 8 <= d.Length;)
                    {
                        int length = Little(d, at + 4);
                        if (length < 0 || length > d.Length - at - 8)
                        {
                            return Damaged;
                        }

                        ReadOnlySpan<byte> type = d.Slice(at, 4);
                        if (!(type.SequenceEqual("VP8 "u8) || type.SequenceEqual("VP8L"u8) || type.SequenceEqual("ALPH"u8) || type.SequenceEqual("ANMF"u8)))
                        {
                            search(data.AsMemory(at + 8, length));
                        }

                        at += 8 + length + (length & 1);
                    }

                    return null;
                }

            default:
                return null;
        }
    }

    private static string? Trailing(byte[] data, int at)
    {
        for (int i = at; i < data.Length; i++)
        {
            if (data[i] != 0)
            {
                return AfterPicture;
            }
        }

        return null;
    }

    // [MS-ODRAW] 2.2.23 to 2.2.31. What some converters leave after a picture's end: the records of the pictures that followed it in a
    // drawing store, the last one often cut off. picture gets each image, inflated; false means the bytes are something else, or hold a
    // picture that is not read here.
    public static bool Blips(ReadOnlySpan<byte> d, long limit, Action<byte[]> picture)
    {
        int at = 0;
        while (at < d.Length && d[at..].ContainsAnyExcept((byte)0))
        {
            if (d.Length - at < 8)
            {
                return false;
            }

            int instance = Little16(d, at) >> 4;
            int type = Little16(d, at + 2);
            uint length = BinaryPrimitives.ReadUInt32LittleEndian(d[(at + 4)..]);
            ReadOnlySpan<byte> body = d.Slice(at + 8, (int)Math.Min(length, (uint)(d.Length - at - 8)));

            // An odd instance value says that a second identifier follows the first.
            int identifiers = 16 * (1 + (instance & 1));
            switch (type)
            {
                case 0xF01A or 0xF01B:
                    // The metafile header ends with a compression byte (0: deflate) and a filter byte.
                    if (body.Length > identifiers + 34)
                    {
                        ReadOnlySpan<byte> stored = body[(identifiers + 34)..];
                        if (body[identifiers + 32] != 0)
                        {
                            picture(stored.ToArray());
                        }
                        else if (Inflate(stored, zlib: true, limit) is { } inflated)
                        {
                            picture(inflated);
                        }
                        else
                        {
                            return false;
                        }
                    }

                    break;
                case 0xF01D or 0xF01E or 0xF029 or 0xF02A:
                    if (body.Length > identifiers + 1)
                    {
                        picture(body[(identifiers + 1)..].ToArray());
                    }

                    break;
                case 0xF01F:
                    // A bitmap without its file header: pixels and a colour table.
                    break;
                default:
                    return false;
            }

            at += 8 + body.Length;
        }

        return true;
    }

    private static string? Tiff(byte[] data, Action<ReadOnlyMemory<byte>> search)
    {
        ReadOnlySpan<byte> d = data;
        bool big = d[0] == 0x4D;
        int U16(ReadOnlySpan<byte> d, int at) => big ? BinaryPrimitives.ReadUInt16BigEndian(d[at..]) : BinaryPrimitives.ReadUInt16LittleEndian(d[at..]);
        int U32(ReadOnlySpan<byte> d, int at) => big ? BinaryPrimitives.ReadInt32BigEndian(d[at..]) : BinaryPrimitives.ReadInt32LittleEndian(d[at..]);
        var directories = new Queue<int>([U32(d, 4)]);
        var seen = new HashSet<int>();
        ReadOnlySpan<byte> widths = [0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8, 4];
        while (directories.TryDequeue(out int at))
        {
            if (at == 0 || !seen.Add(at) || seen.Count > 256)
            {
                continue;
            }

            int count = U16(d, at);
            for (int i = 0; i < count; i++)
            {
                int entry = at + 2 + (12 * i);
                int tag = U16(d, entry);
                int type = U16(d, entry + 2);
                long length = (long)U32(d, entry + 4) * (type < widths.Length ? widths[type] : 1);
                if (length < 0 || length > d.Length)
                {
                    return Damaged;
                }

                int value = length <= 4 ? entry + 8 : U32(d, entry + 8);
                if (tag is 330 or 34665 or 34853)
                {
                    directories.Enqueue(U32(d, value));
                }
                else if (tag is not (273 or 279 or 324 or 325))
                {
                    search(data.AsMemory(value, (int)length));
                }
            }

            directories.Enqueue(U32(d, at + 2 + (12 * count)));
        }

        return null;
    }

    // [MS-EMF] 2.3: the text records, the comment records and, inside them, the [MS-EMFPLUS] string records.
    // text gets each string a record draws, in drawing order; search gets other blocks that may hold words.
    // What a metafile's 8-bit text is written in. The fonts it creates name their character set; only where every one of them is the
    // Western one is it known what the bytes above 127 spell.
    public sealed class EightBit
    {
        private bool _fonts;
        private bool _other;
        private bool _high;

        public bool Uncertain => _high && (_other || !_fonts);

        public void Font(byte characterSet)
        {
            _fonts = true;
            _other |= characterSet != 0;
        }

        // Windows code page 1252: Latin-1 with printable characters in the second control range.
        public string Read(ReadOnlySpan<byte> bytes)
        {
            const string Upper = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";
            _high |= bytes.ContainsAnyExceptInRange((byte)0, (byte)0x7F);
            var text = new char[bytes.Length];
            for (int i = 0; i < bytes.Length; i++)
            {
                text[i] = bytes[i] is >= 0x80 and < 0xA0 ? Upper[bytes[i] - 0x80] : (char)bytes[i];
            }

            return new string(text);
        }
    }

    public static string? Emf(byte[] data, Action<string, double, double> text, Action<ReadOnlyMemory<byte>> search, EightBit eight)
    {
        ReadOnlySpan<byte> d = data;
        string? problem = null;
        int at = 0;
        while (at + 8 <= d.Length)
        {
            int type = Little(d, at);
            int size = Little(d, at + 4);
            if (size < 8 || size > d.Length - at || (size & 3) != 0)
            {
                return "a damaged metafile";
            }

            ReadOnlySpan<byte> record = d.Slice(at, size);
            switch (type)
            {
                case 1:
                    // The header's description names the program and the document.
                    search(data.AsMemory(at + 8, size - 8));
                    break;
                case 70:
                    {
                        int length = Little(record, 8);
                        if (length < 0 || length > size - 12)
                        {
                            return "a damaged metafile";
                        }

                        if (length >= 4 && record.Slice(12, 4).SequenceEqual("EMF+"u8))
                        {
                            problem ??= EmfPlus(data.AsMemory(at + 16, length - 4), text, search);
                        }
                        else if (length >= 8 && record.Slice(12, 4).SequenceEqual("GDIC"u8) && (uint)Little(record, 16) == 0xC0000004)
                        {
                            problem ??= "a metafile holding the same drawing in another format";
                        }
                        else
                        {
                            search(data.AsMemory(at + 12, length));
                        }

                        break;
                    }

                case 83 or 84:
                    problem ??= EmfText(data, at, size, 36, type == 84, text, eight);
                    break;
                case 96 or 97:
                    {
                        int strings = Little(record, 36);
                        if (strings < 0 || strings > size / 40)
                        {
                            return "a damaged metafile";
                        }

                        for (int i = 0; i < strings; i++)
                        {
                            problem ??= EmfText(data, at, size, 40 + (40 * i), type == 97, text, eight);
                        }

                        break;
                    }

                case 108:
                    {
                        int chars = Little(record, 16);
                        int options = Little(record, 20);
                        int start = 36 + ((options & 0x100) != 0 ? 0 : 16);
                        bool narrow = (options & 0x200) != 0;
                        if (chars < 0 || chars > (size - start) / (narrow ? 1 : 2))
                        {
                            return "a damaged metafile";
                        }

                        if ((options & 0x10) != 0)
                        {
                            problem ??= "metafile text drawn by glyph number";
                        }
                        else
                        {
                            ReadOnlySpan<byte> small = record.Slice(start, chars * (narrow ? 1 : 2));
                            text(narrow ? eight.Read(small) : Encoding.Unicode.GetString(small), Little(record, 8), Little(record, 12));
                        }

                        break;
                    }

                case 82:
                    // [MS-EMF] 2.3.7.8: the font's character set is the 24th byte of its description.
                    if (size >= 36)
                    {
                        eight.Font(record[35]);
                    }

                    search(data.AsMemory(at + 12, size - 12));
                    break;
                case 14:
                    return problem;
                case > 122 or (>= 105 and <= 107) or 117 or 119:
                    problem ??= "a metafile record that is not known";
                    break;
            }

            at += size;
        }

        return "a damaged metafile";
    }

    private static float Single(ReadOnlySpan<byte> data, int at) => BitConverter.Int32BitsToSingle(Little(data, at));

    private static string? EmfText(byte[] data, int record, int size, int emrText, bool wide, Action<string, double, double> text, EightBit eight)
    {
        ReadOnlySpan<byte> d = data.AsSpan(record, size);
        int chars = Little(d, emrText + 8);
        int offset = Little(d, emrText + 12);
        int options = Little(d, emrText + 16);
        int width = wide ? 2 : 1;
        if (chars < 0 || offset < 0 || chars > (size - offset) / width)
        {
            return "a damaged metafile";
        }

        if ((options & 0x10) != 0)
        {
            return "metafile text drawn by glyph number";
        }

        // [MS-EMF] 2.2.5: the text record opens with the point the text is placed by.
        text(wide ? Encoding.Unicode.GetString(d.Slice(offset, chars * width)) : eight.Read(d.Slice(offset, chars)), Little(d, emrText), Little(d, emrText + 4));
        return null;
    }

    private static string? EmfPlus(ReadOnlyMemory<byte> data, Action<string, double, double> text, Action<ReadOnlyMemory<byte>> search)
    {
        ReadOnlySpan<byte> d = data.Span;
        string? problem = null;
        for (int at = 0; at + 12 <= d.Length;)
        {
            int type = Little16(d, at);
            int flags = Little16(d, at + 2);
            int size = Little(d, at + 4);
            if (size < 12 || size > d.Length - at)
            {
                return "a damaged metafile";
            }

            ReadOnlySpan<byte> body = d.Slice(at + 12, size - 12);
            if (type == 0x401C)
            {
                int length = Little(body, 8);
                if (length < 0 || length > (body.Length - 28) / 2)
                {
                    return "a damaged metafile";
                }

                text(Encoding.Unicode.GetString(body.Slice(28, length * 2)), Single(body, 12), Single(body, 16));
            }
            else if (type == 0x4036)
            {
                int options = Little(body, 4);
                int length = Little(body, 12);
                if ((options & 1) == 0 || length < 0 || length > (body.Length - 16) / 2)
                {
                    problem ??= "metafile text drawn by glyph number";
                }
                else
                {
                    // The places of the characters follow them.
                    bool placed = body.Length >= 24 + (length * 2);
                    text(Encoding.Unicode.GetString(body.Slice(16, length * 2)), placed ? Single(body, 16 + (length * 2)) : 0, placed ? Single(body, 20 + (length * 2)) : 0);
                }
            }
            else if (type == 0x4008)
            {
                int objectType = (flags >> 8) & 0x7F;

                // An image that is itself a drawing (bitmap type 2), or an object split over several records, is not read.
                if ((flags & 0x8000) != 0 || (objectType == 5 && body.Length >= 8 && Little(body, 4) == 2))
                {
                    problem ??= "a drawing inside a metafile that is not read";
                }
                else if (objectType != 5)
                {
                    search(data.Slice(at + 12, size - 12));
                }
            }
            else if (type is < 0x4001 or > 0x403A)
            {
                problem ??= "a metafile record that is not known";
            }

            at += size;
        }

        return problem;
    }

    // [MS-WMF] 2.1.1.1: the records that draw or set up drawing and write no text.
    private static readonly HashSet<int> DrawingFunctions =
    [
        0x001E, 0x0035, 0x0037, 0x00F7, 0x0102, 0x0103, 0x0104, 0x0105, 0x0106, 0x0107, 0x0108, 0x0127, 0x012A, 0x012B, 0x012C, 0x012D,
        0x012E, 0x0139, 0x0142, 0x0149, 0x01F0, 0x01F9, 0x0201, 0x0209, 0x020A, 0x020B, 0x020C, 0x020D, 0x020E, 0x020F, 0x0211, 0x0213,
        0x0214, 0x0220, 0x0228, 0x0231, 0x0234, 0x02FA, 0x02FB, 0x02FC, 0x0324, 0x0325, 0x0410, 0x0412, 0x0415, 0x0416, 0x0418, 0x0419,
        0x041B, 0x041F, 0x0429, 0x0436, 0x0538, 0x0548, 0x061C, 0x061D, 0x06FF, 0x0817, 0x081A, 0x0830, 0x0922, 0x0940, 0x0B23, 0x0B41,
        0x0D33, 0x0F43,
    ];

    // [MS-WMF] 2.3: text records, and an enhanced metafile carried in escape records.
    public static string? Wmf(byte[] data, Action<string, double, double> text, Action<ReadOnlyMemory<byte>> search, EightBit eight)
    {
        ReadOnlySpan<byte> d = data;
        int at = d.Length >= 40 && (uint)Little(d, 0) == 0x9AC6CDD7 ? 22 : 0;
        at += 18;
        string? problem = null;
        using var enhanced = new MemoryStream();
        while (at + 6 <= d.Length)
        {
            long size = (long)(uint)Little(d, at) * 2;
            int function = Little16(d, at + 4);
            if (size < 6 || size > d.Length - at)
            {
                return "a damaged metafile";
            }

            ReadOnlySpan<byte> body = d.Slice(at + 6, (int)size - 6);
            if (function == 0)
            {
                if (enhanced.Length > 0)
                {
                    problem ??= Emf(enhanced.ToArray(), text, search, eight);
                }

                return problem;
            }

            if (function == 0x0521)
            {
                int length = Little16(body, 0);
                int place = 2 + ((length + 1) & ~1);
                text(eight.Read(body.Slice(2, length)), body.Length >= place + 4 ? (short)Little16(body, place + 2) : 0, body.Length >= place + 4 ? (short)Little16(body, place) : 0);
            }
            else if (function == 0x0A32)
            {
                int length = Little16(body, 4);
                int options = Little16(body, 6);
                if ((options & 0x10) != 0)
                {
                    problem ??= "metafile text drawn by glyph number";
                }
                else
                {
                    text(eight.Read(body.Slice((options & 6) != 0 ? 16 : 8, length)), (short)Little16(body, 2), (short)Little16(body, 0));
                }
            }
            else if (function == 0x0626)
            {
                int escape = Little16(body, 0);
                if (escape == 0x000F && body.Length >= 38 && body.Slice(4, 4).SequenceEqual("WMFC"u8))
                {
                    enhanced.Write(body[38..]);
                }
                else
                {
                    search(data.AsMemory(at + 6, (int)size - 6));
                }
            }
            else if (function == 0x062F)
            {
                // [MS-WMF] names the record and does not describe it.
                problem ??= "metafile text in a record that is not read";
                search(data.AsMemory(at + 6, (int)size - 6));
            }
            else if (!DrawingFunctions.Contains(function))
            {
                problem ??= "a metafile record that is not known";
            }
            else if (function == 0x02FB)
            {
                // [MS-WMF] 2.2.1.2: the character set is the 14th byte of the font.
                if (body.Length > 13)
                {
                    eight.Font(body[13]);
                }

                search(data.AsMemory(at + 6, (int)size - 6));
            }

            at += (int)size;
        }

        return "a damaged metafile";
    }

    // The name table of a font. Embedded fonts have their first 32 bytes obscured (ECMA-376 Part 1 17.8.1), which covers only the first
    // table records, so the name table is found without the key. Such fonts are not compressed: without a name table the whole is read.
    public static void Font(byte[] data, Action<ReadOnlyMemory<byte>> search)
    {
        for (int at = 28; at + 16 <= data.Length && at < 28 + (16 * 64); at += 16)
        {
            if (data.AsSpan(at, 4).SequenceEqual("name"u8))
            {
                int offset = BigEndian(data, at + 8);
                int length = BigEndian(data, at + 12);
                if (offset >= 0 && length >= 0 && length <= data.Length - offset)
                {
                    search(data.AsMemory(offset, length));
                    return;
                }
            }
        }

        search(data);
    }
}
