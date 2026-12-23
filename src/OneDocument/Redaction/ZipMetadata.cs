using System.Buffers.Binary;

namespace RecursiveAI.OneDocument.Redaction;

// The parts of a zip file that are not entry content: the archive comment, per-entry comments, extra fields and local headers. Office never
// writes text there, but other tools do (comments, a second copy of the file name in an Info-ZIP extra field), and untouched entries are
// carried over with their metadata, so a secret can sit in the container outside every part.
// [APPNOTE 6.3.x] 4.3.7 local file header, 4.3.12 central directory header, 4.3.16 end of central directory record.
internal static class ZipMetadata
{
    private const uint EndOfCentralDirectory = 0x06054B50;
    private const uint CentralHeader = 0x02014B50;
    private const uint LocalHeader = 0x04034B50;
    private const ushort Zip64Extra = 0x0001;
    private const ushort UnusedExtra = 0xF0F0;

    public readonly record struct Region(int Start, int Length, string What);

    // Every region of the file that holds header text: the local header (name and extra field), the central header (name, extra field,
    // comment) and the archive comment. Entry content is not included. Empty when the file is not a plain zip.
    public static List<Region> Regions(byte[] zip)
    {
        var regions = new List<Region>();
        if (!TryFindDirectory(zip, out int eocd, out int count, out int directoryStart))
        {
            return regions;
        }

        int commentLength = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(eocd + 20));
        if (commentLength > 0 && eocd + 22 + commentLength <= zip.Length)
        {
            regions.Add(new Region(eocd + 22, commentLength, "archive comment"));
        }

        int p = directoryStart;
        for (int i = 0; i < count && p + 46 <= zip.Length && BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(p)) == CentralHeader; i++)
        {
            int n = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(p + 28));
            int m = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(p + 30));
            int k = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(p + 32));
            uint local = BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(p + 42));
            if (p + 46 + n + m + k > zip.Length)
            {
                break;
            }

            regions.Add(new Region(p + 46, n + m + k, "central directory entry"));
            if (local != uint.MaxValue && local + 30L <= zip.Length && BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan((int)local)) == LocalHeader)
            {
                int ln = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan((int)local + 26));
                int lm = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan((int)local + 28));
                if (local + 30L + ln + lm <= zip.Length)
                {
                    regions.Add(new Region((int)local + 30, ln + lm, "local header"));
                }
            }

            p += 46 + n + m + k;
        }

        return regions;
    }

    // Blanks the comments and the extra fields in place; names stay, they are the part names. An extra field can hold any bytes, so only the
    // zip64 sizes, which reading needs, are kept. Returns the number of comments and extra fields blanked that held something of their own.
    // A comment becomes spaces and an extra field keeps its length, so no offset or length in the file changes.
    public static int Clear(byte[] zip)
    {
        if (!TryFindDirectory(zip, out int eocd, out int count, out int directoryStart))
        {
            return 0;
        }

        int cleared = 0;
        int commentLength = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(eocd + 20));
        if (commentLength > 0 && eocd + 22 + commentLength <= zip.Length && Blank(zip.AsSpan(eocd + 22, commentLength)))
        {
            cleared++;
        }

        int p = directoryStart;
        for (int i = 0; i < count && p + 46 <= zip.Length && BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(p)) == CentralHeader; i++)
        {
            int n = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(p + 28));
            int m = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(p + 30));
            int k = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(p + 32));
            uint local = BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(p + 42));
            if (p + 46 + n + m + k > zip.Length)
            {
                break;
            }

            int zip64 = (IsWide(zip, p + 20) ? 8 : 0) + (IsWide(zip, p + 24) ? 8 : 0) + (local == uint.MaxValue ? 8 : 0)
                + (BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(p + 34)) == ushort.MaxValue ? 4 : 0);
            if (ClearExtra(zip.AsSpan(p + 46 + n, m), zip64))
            {
                cleared++;
            }

            if (k > 0 && Blank(zip.AsSpan(p + 46 + n + m, k)))
            {
                cleared++;
            }

            if (local != uint.MaxValue && local + 30L <= zip.Length && BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan((int)local)) == LocalHeader)
            {
                int ln = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan((int)local + 26));
                int lm = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan((int)local + 28));
                if (local + 30L + ln + lm <= zip.Length)
                {
                    // A local header holds both sizes or none [APPNOTE 4.5.3]; with a data descriptor the field also says the descriptor is wide.
                    bool wide = IsWide(zip, (int)local + 18) || IsWide(zip, (int)local + 22) || (zip[(int)local + 6] & 8) != 0;
                    if (ClearExtra(zip.AsSpan((int)local + 30 + ln, lm), wide ? 16 : 0))
                    {
                        cleared++;
                    }
                }
            }

            p += 46 + n + m + k;
        }

        return cleared;
    }

    private static bool Blank(Span<byte> comment)
    {
        bool any = false;
        foreach (byte b in comment)
        {
            if (b != 0x20)
            {
                any = true;
                break;
            }
        }

        comment.Fill(0x20);
        return any;
    }

    private static bool IsWide(byte[] zip, int at) => BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(at)) == uint.MaxValue;

    // Times, owners and alignment padding are not text; blanking them is no news to the caller.
    private static bool IsBinaryExtra(ushort id) => id is 0x000A or 0x5455 or 0x5855 or 0x7855 or 0x7875 or 0xA220 or Zip64Extra or UnusedExtra;

    // Rewrites an extra field as the zip64 values it needs followed by one field of zeros under an id nobody uses, which readers skip.
    private static bool ClearExtra(Span<byte> extra, int zip64Length)
    {
        bool held = false;
        byte[]? zip64 = null;
        int at = 0;
        while (at + 4 <= extra.Length)
        {
            ushort id = BinaryPrimitives.ReadUInt16LittleEndian(extra[at..]);
            int size = BinaryPrimitives.ReadUInt16LittleEndian(extra[(at + 2)..]);
            if (at + 4 + size > extra.Length)
            {
                break;
            }

            Span<byte> data = extra.Slice(at + 4, size);
            if (id == Zip64Extra && zip64 is null && zip64Length > 0)
            {
                zip64 = data[..Math.Min(size, zip64Length)].ToArray();
            }
            else if (!IsBinaryExtra(id) && data.ContainsAnyExcept((byte)0))
            {
                held = true;
            }

            at += 4 + size;
        }

        // What is left is not a field at all.
        held |= extra[at..].ContainsAnyExcept((byte)0);
        extra.Clear();
        int next = 0;
        if (zip64 is not null)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(extra, Zip64Extra);
            BinaryPrimitives.WriteUInt16LittleEndian(extra[2..], (ushort)zip64.Length);
            zip64.CopyTo(extra[4..]);
            next = 4 + zip64.Length;
        }

        if (extra.Length - next >= 4)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(extra[next..], UnusedExtra);
            BinaryPrimitives.WriteUInt16LittleEndian(extra[(next + 2)..], (ushort)(extra.Length - next - 4));
        }

        return held;
    }

    private static bool TryFindDirectory(byte[] zip, out int eocd, out int count, out int directoryStart)
    {
        eocd = -1;
        count = 0;
        directoryStart = 0;
        int earliest = Math.Max(0, zip.Length - 22 - 65535);
        for (int i = zip.Length - 22; i >= earliest; i--)
        {
            if (BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(i)) == EndOfCentralDirectory
                && i + 22 + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(i + 20)) == zip.Length)
            {
                eocd = i;
                break;
            }
        }

        if (eocd < 0)
        {
            return false;
        }

        count = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(eocd + 10));
        uint start = BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(eocd + 16));
        if (count == 0xFFFF || start == uint.MaxValue || start >= zip.Length)
        {
            return false; // Zip64 archives are not interpreted here
        }

        directoryStart = (int)start;
        return true;
    }
}
