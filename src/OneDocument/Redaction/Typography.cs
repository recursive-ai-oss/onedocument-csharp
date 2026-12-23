using System.Buffers;
using System.Text;

namespace RecursiveAI.OneDocument.Redaction;

// The differences a plain-text search does not see: straight and curly quotes and apostrophes, ordinary and no-break spaces, ordinary and
// no-break hyphens, and soft hyphens, which are invisible unless a line breaks at them. Regular expressions are matched as written.
internal static class Typography
{
    public const char SoftHyphen = '\u00AD';

    // Every character that stands for another one, and the soft hyphen.
    private const string Others = "\u00AD\u2018\u2019\u201A\u201B\u02BC\u201C\u201D\u201E\u201F\u00A0\u202F\u2007\u2010\u2011";

    private static readonly SearchValues<char> Variants = SearchValues.Create(Others);

    public static char Fold(char c) => c switch
    {
        '\u2018' or '\u2019' or '\u201A' or '\u201B' or '\u02BC' => '\'',
        '\u201C' or '\u201D' or '\u201E' or '\u201F' => '"',
        '\u00A0' or '\u202F' or '\u2007' => ' ',
        '\u2010' or '\u2011' => '-',
        _ => c,
    };

    public static bool HasVariants(ReadOnlySpan<char> text) => text.ContainsAny(Variants);

    // The form a literal is compared in. A literal of nothing but soft hyphens has no such form and is compared as written.
    public static string Canonical(string literal)
    {
        if (!HasVariants(literal))
        {
            return literal;
        }

        var sb = new StringBuilder(literal.Length);
        foreach (char c in literal)
        {
            if (c != SoftHyphen)
            {
                sb.Append(Fold(c));
            }
        }

        return sb.Length == 0 ? literal : sb.ToString();
    }

    // Appends every non-overlapping place the canonical literal is found, as (start, length) in the input as it stands.
    public static void FindAll(string input, string canonical, StringComparison comparison, List<(int Start, int Length)> spans)
    {
        string searched = input;
        int[]? map = null;
        if (HasVariants(input) && !(canonical.Length > 0 && canonical[0] == SoftHyphen))
        {
            var chars = new char[input.Length];
            map = new int[input.Length];
            int length = 0;
            for (int i = 0; i < input.Length; i++)
            {
                if (input[i] != SoftHyphen)
                {
                    chars[length] = Fold(input[i]);
                    map[length++] = i;
                }
            }

            searched = new string(chars, 0, length);
        }

        int from = 0;
        while (from <= searched.Length - canonical.Length)
        {
            int at = searched.IndexOf(canonical, from, comparison);
            if (at < 0)
            {
                break;
            }

            if (map is null)
            {
                spans.Add((at, canonical.Length));
            }
            else
            {
                spans.Add((map[at], map[at + canonical.Length - 1] + 1 - map[at]));
            }

            from = at + canonical.Length;
        }
    }

    // What one place that was taken writes differently from the literal, as pairs of (in the document, in the search text).
    // A soft hyphen only one side has is (U+00AD, none).
    public static IEnumerable<(char Found, char Wanted)> Differences(string literal, string found)
    {
        for (int i = 0, k = 0; i < found.Length || k < literal.Length;)
        {
            char a = i < found.Length ? found[i] : '\0';
            char b = k < literal.Length ? literal[k] : '\0';
            if (a == SoftHyphen && b != SoftHyphen)
            {
                yield return (SoftHyphen, '\0');
                i++;
                continue;
            }

            if (b == SoftHyphen && a != SoftHyphen)
            {
                yield return (SoftHyphen, '\0');
                k++;
                continue;
            }

            if (a != b && Fold(a) == Fold(b))
            {
                yield return (a, b);
            }

            i++;
            k++;
        }
    }

    // The same search in bytes read as text: stride 1 is UTF-8 (or Latin-1), 2 UTF-16 little-endian, 3 big-endian. Returns byte ranges.
    public static IEnumerable<(int At, int Length, int Stride)> FindInBytes(byte[] data, string literal, bool latin1Too = true)
    {
        string canonical = Canonical(literal);
        bool stands = canonical.AsSpan().ContainsAny("'\" -");
        bool utf8 = data.AsSpan().IndexOf([(byte)0xC2, (byte)0xAD]) >= 0
            || (stands && (data.AsSpan().IndexOf([(byte)0xE2, (byte)0x80]) >= 0 || data.AsSpan().IndexOf([(byte)0xC2, (byte)0xA0]) >= 0 || data.AsSpan().IndexOf([(byte)0xCA, (byte)0xBC]) >= 0));
        if (utf8)
        {
            foreach ((int at, int length) in Scan(data, canonical, 1, 0, utf8: true))
            {
                yield return (at, length, 1);
            }
        }

        if (latin1Too && (data.AsSpan().Contains((byte)0xAD) || (stands && data.AsSpan().Contains((byte)0xA0))) && !canonical.AsSpan().ContainsAnyExceptInRange('\0', '\u00FF'))
        {
            foreach ((int at, int length) in Scan(data, canonical, 1, 0, utf8: false))
            {
                yield return (at, length, 1);
            }
        }

        for (int stride = 2; stride <= 3; stride++)
        {
            if (!HasWideVariant(data, stride == 3, stands))
            {
                continue;
            }

            for (int alignment = 0; alignment < 2; alignment++)
            {
                foreach ((int at, int length) in Scan(data, canonical, stride, alignment, utf8: false))
                {
                    yield return (at, length, stride);
                }
            }
        }
    }

    private static bool HasWideVariant(byte[] data, bool bigEndian, bool stands)
    {
        Span<byte> pair = stackalloc byte[2]; // one code unit
        foreach (char c in Others)
        {
            if (!stands && c != SoftHyphen)
            {
                continue;
            }

            pair[bigEndian ? 1 : 0] = (byte)c;
            pair[bigEndian ? 0 : 1] = (byte)(c >> 8);
            if (data.AsSpan().IndexOf(pair) >= 0)
            {
                return true;
            }
        }

        return false;
    }

    // Knuth-Morris-Pratt over the decoded, folded characters, remembering where the last characters began.
    private static IEnumerable<(int At, int Length)> Scan(byte[] data, string canonical, int stride, int alignment, bool utf8)
    {
        int m = canonical.Length;
        var back = new int[m];
        for (int i = 1, k = 0; i < m; i++)
        {
            while (k > 0 && canonical[i] != canonical[k])
            {
                k = back[k - 1];
            }

            if (canonical[i] == canonical[k])
            {
                k++;
            }

            back[i] = k;
        }

        var starts = new int[m];
        long read = 0;
        int matched = 0;
        var units = new char[2];
        for (int at = alignment; at + (stride == 1 ? 1 : 2) <= data.Length;)
        {
            int count = 1;
            int used;
            if (stride != 1)
            {
                units[0] = stride == 2 ? (char)(data[at] | (data[at + 1] << 8)) : (char)((data[at] << 8) | data[at + 1]);
                used = 2;
            }
            else if (utf8 && data[at] >= 0x80)
            {
                if (Rune.DecodeFromUtf8(data.AsSpan(at), out Rune rune, out used) == OperationStatus.Done)
                {
                    count = rune.EncodeToUtf16(units);
                }
                else
                {
                    units[0] = '\uFFFD';
                }
            }
            else
            {
                units[0] = (char)data[at];
                used = 1;
            }

            for (int u = 0; u < count; u++)
            {
                if (units[u] == SoftHyphen)
                {
                    continue;
                }

                char c = Fold(units[u]);
                starts[(int)(read++ % m)] = at;
                while (matched > 0 && canonical[matched] != c)
                {
                    matched = back[matched - 1];
                }

                if (canonical[matched] == c && ++matched == m)
                {
                    int first = starts[(int)((read - m) % m)];
                    yield return (first, at + used - first);
                    matched = 0;
                }
            }

            at += used;
        }
    }
}
