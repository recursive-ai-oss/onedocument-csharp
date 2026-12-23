using System.Linq;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;

namespace RecursiveAI.OneDocument.Redaction.Check;

// The entries of a zip file, read from its bytes. Every byte of the file has to be accounted for: what lies outside the entries the
// directory lists is handed back to be searched.
internal static class CheckZip
{
    internal sealed record Entry(string Name, byte[] Data, bool Readable);

    public static bool IsZip(ReadOnlySpan<byte> data) => data.StartsWith("PK\u0003\u0004"u8) || data.StartsWith("PK\u0005\u0006"u8);

    // outside is told of names, comments, extra fields and stray bytes; problem of anything that keeps an entry from being read.
    public static List<Entry> Read(byte[] file, OfficeLimits limits, ref long budget, Action<ReadOnlyMemory<byte>, bool> outside, Action<string> problem)
    {
        ReadOnlySpan<byte> data = file;
        int end = -1;
        for (int at = data.Length - 22; at >= 0 && at >= data.Length - 22 - ushort.MaxValue; at--)
        {
            if (U32(data, at) == 0x06054B50 && at + 22 + U16(data, at + 20) == data.Length)
            {
                end = at;
                break;
            }
        }

        if (end < 0)
        {
            throw new FormatException("No end of the zip directory.");
        }

        long count = U16(data, end + 10);
        long directorySize = U32(data, end + 12);
        long directory = U32(data, end + 16);
        int directoryEnd = end;
        if (end >= 20 && U32(data, end - 20) == 0x07064B50)
        {
            int record = checked((int)U64(data, end - 12));
            if (U32(data, record) != 0x06064B50)
            {
                throw new FormatException("The zip64 record is missing.");
            }

            count = (long)U64(data, record + 32);
            directorySize = (long)U64(data, record + 40);
            directory = (long)U64(data, record + 48);
            directoryEnd = record;
        }

        outside(file.AsMemory(end + 22), false);
        if (count > limits.MaxPartCount)
        {
            throw new FormatException("Too many zip entries.");
        }

        var covered = new List<(long Start, long End)> { (directory, data.Length) };
        if (directory + directorySize != directoryEnd)
        {
            problem("bytes between the zip directory and its end");
        }

        var entries = new List<Entry>();
        int p = checked((int)directory);
        for (long i = 0; i < count; i++)
        {
            if (U32(data, p) != 0x02014B50)
            {
                throw new FormatException("The zip directory is damaged.");
            }

            int flags = U16(data, p + 8);
            int method = U16(data, p + 10);
            long packed = U32(data, p + 20);
            long size = U32(data, p + 24);
            int nameLength = U16(data, p + 28);
            int extraLength = U16(data, p + 30);
            int commentLength = U16(data, p + 32);
            long local = U32(data, p + 42);
            ReadOnlyMemory<byte> name = file.AsMemory(p + 46, nameLength);
            ReadOnlySpan<byte> extra = data.Slice(p + 46 + nameLength, extraLength);

            // The zip64 extra field holds, in this order, whichever values did not fit.
            for (int x = 0; x + 4 <= extra.Length; x += 4 + U16(extra, x + 2))
            {
                if (U16(extra, x) == 1)
                {
                    int v = x + 4;
                    if (size == uint.MaxValue)
                    {
                        size = (long)U64(extra, v);
                        v += 8;
                    }

                    if (packed == uint.MaxValue)
                    {
                        packed = (long)U64(extra, v);
                        v += 8;
                    }

                    if (local == uint.MaxValue)
                    {
                        local = (long)U64(extra, v);
                    }
                }
            }

            outside(name, true);
            outside(file.AsMemory(p + 46 + nameLength, extraLength), false);
            outside(file.AsMemory(p + 46 + nameLength + extraLength, commentLength), false);
            p += 46 + nameLength + extraLength + commentLength;

            int l = checked((int)local);
            if (U32(data, l) != 0x04034B50)
            {
                throw new FormatException("A zip entry is not where the directory says.");
            }

            int localName = U16(data, l + 26);
            int localExtra = U16(data, l + 28);
            outside(file.AsMemory(l + 30, localName), true);
            outside(file.AsMemory(l + 30 + localName, localExtra), false);
            int start = l + 30 + localName + localExtra;
            int stop = checked((int)(start + packed));
            if ((flags & 8) != 0)
            {
                // The data descriptor, with or without its signature, in either width.
                int sig = stop + 4 <= data.Length && U32(data, stop) == 0x08074B50 ? 4 : 0;
                bool wide = stop + sig + 20 <= data.Length && (long)U64(data, stop + sig + 4) == packed;
                stop += sig + (wide ? 20 : 12);
            }

            covered.Add((l, stop));

            string entryName = Encoding.UTF8.GetString(name.Span);
            if ((flags & 1) != 0 || method is not (0 or 8))
            {
                problem("an entry that is encrypted or compressed in another way: " + entryName);
                entries.Add(new Entry(entryName, [], false));
                continue;
            }

            if (size > limits.MaxPartSize || size > budget || size < 0)
            {
                problem("an entry too large to check: " + entryName);
                entries.Add(new Entry(entryName, [], false));
                continue;
            }

            budget -= size;
            byte[] content = new byte[size];
            if (method == 0)
            {
                if (packed != size)
                {
                    throw new FormatException("A stored zip entry has two sizes.");
                }

                data.Slice(start, (int)size).CopyTo(content);
            }
            else
            {
                using var deflate = new DeflateStream(new MemoryStream(file, start, checked((int)packed), writable: false), CompressionMode.Decompress);
                deflate.ReadExactly(content);
                if (deflate.ReadByte() >= 0)
                {
                    throw new FormatException("A zip entry is longer than the directory says.");
                }
            }

            entries.Add(new Entry(entryName, content, true));
        }

        covered.Sort();
        long reached = 0;
        foreach ((long s, long e) in covered)
        {
            if (s > reached)
            {
                problem("bytes in the zip file that belong to no entry");
                outside(file.AsMemory((int)reached, (int)(s - reached)), false);
            }

            reached = Math.Max(reached, e);
        }

        return entries;
    }

    private static ushort U16(ReadOnlySpan<byte> data, int at) => BinaryPrimitives.ReadUInt16LittleEndian(data[at..]);

    private static uint U32(ReadOnlySpan<byte> data, int at) => BinaryPrimitives.ReadUInt32LittleEndian(data[at..]);

    private static ulong U64(ReadOnlySpan<byte> data, int at) => BinaryPrimitives.ReadUInt64LittleEndian(data[at..]);
}
