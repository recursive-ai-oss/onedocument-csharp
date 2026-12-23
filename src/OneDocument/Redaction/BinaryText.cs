using System.Linq;
using System.Text;

namespace RecursiveAI.OneDocument.Redaction;

// Reading and overwriting text inside parts that are not XML (embedded objects, macro projects, picture metadata). A match is overwritten in
// place with 'X' so the part keeps its length and structure; nothing is parsed.
internal static class BinaryText
{
    private const int MinimumRun = 4;

    public static bool IsZip(ReadOnlySpan<byte> b) => b.Length >= 4 && b[0] == 0x50 && b[1] == 0x4B && b[2] == 0x03 && b[3] == 0x04;

        private static readonly string[] ImageExtensions = [".png", ".jpg", ".jpeg", ".gif", ".tif", ".tiff", ".bmp", ".emf", ".wmf", ".webp", ".jfif", ".pct", ".pict"];

    public static bool IsImageName(string name)
    {
        foreach (string ext in ImageExtensions)
        {
            if (name.EndsWith(ext, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    // Pictures hold compressed data that looks like text by chance, so a pattern only counts there in long runs and when it matches at least this much.
    public const int ImageMinimumRun = 8;

    public const int ImageMinimumMatch = 6;

    public readonly record struct Run(int ByteStart, int Stride, string Text);

    // Printable ASCII runs of at least four characters, as one byte per character and as UTF-16LE (both alignments).
    public static IEnumerable<Run> Runs(byte[] data, int minimumRun = MinimumRun)
    {
        foreach (Run r in RunsOf(data, 1, 0, minimumRun))
        {
            yield return r;
        }

        for (int alignment = 0; alignment < 2; alignment++)
        {
            foreach (Run r in RunsOf(data, 2, alignment, minimumRun))
            {
                yield return r;
            }

            // Big-endian text (the name table of an embedded font, strings of an included PDF): the zero byte comes first.
            foreach (Run r in RunsOf(data, 2, alignment, minimumRun, bigEndian: true))
            {
                yield return r;
            }
        }
    }

    private static bool Printable(byte b) => b is >= 0x20 and <= 0x7E or 9 or 10 or 13;

    private static IEnumerable<Run> RunsOf(byte[] data, int stride, int alignment, int minimumRun, bool bigEndian = false)
    {
        var sb = new StringBuilder();
        int start = -1;
        for (int i = alignment; i + stride <= data.Length; i += stride)
        {
            // The index of the character's own byte: the second of the pair when the zero byte comes first.
            int at = bigEndian ? i + 1 : i;
            bool ok = Printable(data[at]) && (stride == 1 || data[bigEndian ? i : i + 1] == 0);
            if (ok)
            {
                if (start < 0)
                {
                    start = at;
                }

                sb.Append((char)data[at]);
                continue;
            }

            if (sb.Length >= minimumRun)
            {
                yield return new Run(start, stride, sb.ToString());
            }

            sb.Clear();
            start = -1;
        }

        if (sb.Length >= minimumRun)
        {
            yield return new Run(start, stride, sb.ToString());
        }
    }

    public static IEnumerable<(byte[] Needle, int Stride)> Needles(string literal)
    {
        yield return (Encoding.UTF8.GetBytes(literal), 1);
        yield return (Encoding.Unicode.GetBytes(literal), 2);
        yield return (Encoding.BigEndianUnicode.GetBytes(literal), 3);
        bool latin1 = true;
        foreach (char c in literal)
        {
            latin1 &= c < 256;
        }

        if (latin1)
        {
            yield return (Encoding.Latin1.GetBytes(literal), 1);
        }
    }

    public static IEnumerable<int> Find(byte[] data, byte[] needle)
    {
        if (needle.Length == 0)
        {
            yield break;
        }

        int from = 0;
        while (from <= data.Length - needle.Length)
        {
            int at = data.AsSpan(from).IndexOf(needle);
            if (at < 0)
            {
                yield break;
            }

            yield return from + at;
            from += at + 1;
        }
    }

    // Where a literal is written in the bytes: as typed, in its plain form, and with the differences a plain-text search does not see.
    // The caller may overwrite a place before asking for the next.
    internal static IEnumerable<(int At, int Length, int Stride)> Hits(byte[] data, string literal)
    {
        string canonical = Typography.Canonical(literal);
        foreach (string form in canonical == literal ? [literal] : (string[])[literal, canonical])
        {
            foreach ((byte[] needle, int stride) in Needles(form))
            {
                foreach (int at in Find(data, needle).ToArray())
                {
                    yield return (at, needle.Length, stride);
                }
            }
        }

        foreach ((int At, int Length, int Stride) hit in Typography.FindInBytes(data, literal).ToArray())
        {
            yield return hit;
        }
    }

    // Does the data hold the literal?
    public static bool Holds(byte[] data, string literal) => Hits(data, literal).Any();

    // What a place in the bytes says, to report how it differs from the literal; a soft hyphen or a quote in Latin-1 is one byte.
    private static string Decode(byte[] data, int at, int length, int stride, string literal)
    {
        if (stride != 1)
        {
            return (stride == 2 ? Encoding.Unicode : Encoding.BigEndianUnicode).GetString(data, at, length);
        }

        string utf8 = Encoding.UTF8.GetString(data, at, length);
        return utf8.Contains('\uFFFD') && !literal.Contains('\uFFFD') ? Encoding.Latin1.GetString(data, at, length) : utf8;
    }

    // Overwrites matches in place; returns how many.
    public static int Redact(byte[] data, RedactionContext ctx, bool literalOnly, string location, bool patterns = true)
    {
        int count = 0;
        for (int i = 0; i < ctx.Plan.Matches.Count; i++)
        {
            RedactionMatch m = ctx.Plan.Matches[i];
            if (m.IsRegex)
            {
                continue;
            }

            foreach ((int at, int length, int stride) in Hits(data, m.PatternText))
            {
                ctx.NoteVariants(i, Decode(data, at, length, stride, m.PatternText), location);
                Overwrite(data, at, length, stride);
                count++;
            }
        }

        if (!patterns)
        {
            return count;
        }

        var spans = new List<(int Start, int Length)>();
        foreach (Run run in Runs(data, literalOnly ? ImageMinimumRun : MinimumRun).ToArray())
        {
            if (!ctx.FindSpans(run.Text, location, spans))
            {
                continue;
            }

            foreach ((int s, int l) in spans.ToArray())
            {
                if (literalOnly && l < ImageMinimumMatch && !IsLiteralHit(ctx, run.Text.Substring(s, l)))
                {
                    continue;
                }

                for (int k = 0; k < l; k++)
                {
                    data[run.ByteStart + ((s + k) * run.Stride)] = (byte)'X';
                }

                count++;
            }
        }

        return count;
    }

    private static bool IsLiteralHit(RedactionContext ctx, string text)
    {
        foreach (RedactionMatch m in ctx.Plan.Matches)
        {
            if (!m.IsRegex && string.Equals(m.CanonicalText, Typography.Canonical(text), m.IgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal))
            {
                return true;
            }
        }

        return false;
    }

    private static void Overwrite(byte[] data, int at, int length, int stride)
    {
        if (stride is 2 or 3)
        {
            // 2: UTF-16 little-endian, the character first; 3: big-endian, the zero byte first.
            for (int k = 0; k + 1 < length; k += 2)
            {
                data[at + k] = stride == 2 ? (byte)'X' : (byte)0;
                data[at + k + 1] = stride == 2 ? (byte)0 : (byte)'X';
            }

            return;
        }

        data.AsSpan(at, length).Fill((byte)'X');
    }
}
