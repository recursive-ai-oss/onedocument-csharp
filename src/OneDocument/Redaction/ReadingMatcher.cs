using System.Numerics;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// Which characters of a chunk a match covers in any reading.
internal static class ReadingMatcher
{
    private const int MaxChoices = 12;
    private const int MaxNamespaces = 6;
    private const long MaxLiteralWords = 1 << 22;

    // How much of the ways a chunk can be read was tried.
    internal enum Coverage
    {
        Every, // every mixture
        Views, // the views a reader can choose, but not every mixture of accepted, rejected and branches
        Partial, // not even those
    }

    // covered and text describe one stream (visible text or field codes).
    public static Coverage Cover(ReadingFlow flow, bool code, RedactionContext ctx, string location, out string text, out int[] starts, out bool[] covered)
    {
        var sb = new StringBuilder();
        starts = new int[flow.Items.Count + 1];
        for (int i = 0; i < flow.Items.Count; i++)
        {
            starts[i] = sb.Length;
            ReadingFlow.Item item = flow.Items[i];
            if (item.Kind == ReadingFlow.ItemKind.Break)
            {
                sb.Append('\0'); // XML text cannot hold U+0000, so nothing matches across it
            }
            else if (item.Kind == ReadingFlow.ItemKind.Text && item.Segment.Code == code)
            {
                sb.Append(item.Segment.Text);
            }
        }

        starts[flow.Items.Count] = sb.Length;
        text = sb.ToString();
        covered = new bool[text.Length];
        if (text.Length == 0)
        {
            return Coverage.Every;
        }

        // What formatting shows in capitals is matched as stored and as shown: now, before the tracked changes, or by any formatting.
        var readings = new List<string> { text };
        foreach (Capitals way in (ReadOnlySpan<Capitals>)[Redaction.Capitals.Now, Redaction.Capitals.Before, Redaction.Capitals.Maybe])
        {
            string shown = Shown(flow, code, text, starts, way);
            if (!readings.Contains(shown))
            {
                readings.Add(shown);
            }
        }

        Coverage coverage = Coverage.Every;
        bool patterns = false;
        for (int index = 0; index < ctx.Plan.Matches.Count; index++)
        {
            RedactionMatch match = ctx.Plan.Matches[index];
            if (match.IsRegex)
            {
                patterns = true;
                continue;
            }

            foreach (string reading in readings)
            {
                var taken = new bool[reading.Length];
                if (!Literal(match, reading, flow.Groups, starts, taken))
                {
                    coverage = Coverage.Partial;
                }

                for (int i = 0; i < taken.Length; i++)
                {
                    if (taken[i])
                    {
                        covered[i] = true;
                        ctx.NoteVariants(index, reading.AsSpan(i, 1), location);
                    }
                }
            }
        }

        if (patterns)
        {
            foreach (string reading in readings)
            {
                var tried = Patterns(flow, code, reading, starts, covered, ctx, location);
                coverage = (Coverage)Math.Max((int)coverage, (int)tried);
            }
        }

        return coverage;
    }

    private static string Shown(ReadingFlow flow, bool code, string text, int[] starts, Capitals way)
    {
        char[]? shown = null;
        for (int i = 0; i < flow.Items.Count; i++)
        {
            ReadingFlow.Item item = flow.Items[i];
            if (item.Kind == ReadingFlow.ItemKind.Text && item.Segment.Code == code && (item.Segment.Caps & way) != 0)
            {
                shown ??= text.ToCharArray();
                for (int k = starts[i]; k < starts[i + 1]; k++)
                {
                    shown[k] = char.ToUpperInvariant(shown[k]);
                }
            }
        }

        return shown is null ? text : new string(shown);
    }

    // Every reading at once: a shift-and automaton over the text in which a group may also be jumped over. A character is covered when a match
    // can start before it, run through it and be completed after it.
    private static bool Literal(RedactionMatch match, string text, List<ReadingFlow.Group> groups, int[] starts, bool[] covered)
    {
        string pattern = match.CanonicalText;
        int n = text.Length;
        int m = pattern.Length;
        if (m > n)
        {
            return true;
        }

        // A soft hyphen is passed over: the text reads on across it.
        bool passes = pattern[0] != Typography.SoftHyphen;
        if (passes && Typography.HasVariants(text))
        {
            text = string.Create(n, text, static (to, from) =>
            {
                for (int i = 0; i < from.Length; i++)
                {
                    to[i] = Typography.Fold(from[i]);
                }
            });
        }

        if (match.IgnoreCase)
        {
            pattern = pattern.ToUpperInvariant();
            text = text.ToUpperInvariant();
        }

        int words = (m / 64) + 1;
        if ((long)(n + 1) * words > MaxLiteralWords)
        {
            return false;
        }

        var equal = new Dictionary<char, ulong[]>();
        for (int k = 0; k < m; k++)
        {
            if (!equal.TryGetValue(pattern[k], out ulong[]? bits))
            {
                equal[pattern[k]] = bits = new ulong[words];
            }

            bits[k / 64] |= 1UL << (k % 64);
        }

        var jumps = new List<int>?[n];
        foreach (ReadingFlow.Group g in groups)
        {
            int from = starts[g.From];
            int to = starts[g.To];
            if (from < to)
            {
                (jumps[from] ??= []).Add(to);
            }
        }

        var forward = new ulong[(n + 1) * words];
        for (int b = 0; b < n; b++)
        {
            forward[b * words] |= 1;
            if (jumps[b] is { } targets)
            {
                foreach (int to in targets)
                {
                    for (int w = 0; w < words; w++)
                    {
                        forward[(to * words) + w] |= forward[(b * words) + w];
                    }
                }
            }

            if (passes && text[b] == Typography.SoftHyphen)
            {
                for (int w = 0; w < words; w++)
                {
                    forward[((b + 1) * words) + w] |= forward[(b * words) + w];
                }
            }
            else if (equal.TryGetValue(text[b], out ulong[]? eq))
            {
                ulong carry = 0;
                for (int w = 0; w < words; w++)
                {
                    ulong live = forward[(b * words) + w] & eq[w];
                    forward[((b + 1) * words) + w] |= (live << 1) | carry;
                    carry = live >> 63;
                }
            }
        }

        var backward = new ulong[(n + 1) * words];
        backward[(n * words) + (m / 64)] = 1UL << (m % 64);
        for (int b = n - 1; b >= 0; b--)
        {
            if (passes && text[b] == Typography.SoftHyphen)
            {
                for (int w = 0; w < words; w++)
                {
                    ulong on = backward[((b + 1) * words) + w];
                    backward[(b * words) + w] |= on;

                    // Inside a match only: not before its first character or after its last.
                    ulong inside = on & forward[(b * words) + w];
                    inside &= w == 0 ? ~1UL : ~0UL;
                    inside &= w == m / 64 ? ~(1UL << (m % 64)) : ~0UL;
                    covered[b] |= inside != 0;
                }
            }
            else if (equal.TryGetValue(text[b], out ulong[]? eq))
            {
                for (int w = 0; w < words; w++)
                {
                    ulong next = backward[((b + 1) * words) + w] >> 1;
                    if (w + 1 < words)
                    {
                        next |= backward[((b + 1) * words) + w + 1] << 63;
                    }

                    ulong live = next & eq[w];
                    backward[(b * words) + w] |= live;
                    covered[b] |= (live & forward[(b * words) + w]) != 0;
                }
            }

            backward[(b * words) + (m / 64)] |= 1UL << (m % 64);
            if (jumps[b] is { } targets)
            {
                foreach (int to in targets)
                {
                    for (int w = 0; w < words; w++)
                    {
                        backward[(b * words) + w] |= backward[(to * words) + w];
                    }
                }
            }
        }

        return true;
    }

    private enum Changes
    {
        Accepted,
        Rejected,
        Shown,
    }

    // Regular expressions need whole strings, so readings are written out one by one: every mixture while there are few, otherwise the views a
    // reader can choose (changes accepted, rejected or shown, hidden text in or out, each branch), which takes time in proportion to the text.
    private static Coverage Patterns(ReadingFlow flow, bool code, string text, int[] starts, bool[] covered, RedactionContext ctx, string location)
    {
        var joins = new List<int>();
        for (int i = 0; i < flow.Items.Count; i++)
        {
            if (flow.Items[i].Kind == ReadingFlow.ItemKind.Join)
            {
                joins.Add(i);
            }
        }

        List<ReadingFlow.Group> groups = flow.Groups;
        var startingAt = new List<int>?[flow.Items.Count];
        for (int g = 0; g < groups.Count; g++)
        {
            (startingAt[groups[g].From] ??= []).Add(g);
        }

        var reading = new StringBuilder();
        var places = new List<int>();
        var spans = new List<(int Start, int Length)>();

        void Flush()
        {
            if (reading.Length == 0)
            {
                return;
            }

            string value = reading.ToString();
            foreach (RedactionMatch match in ctx.Plan.Matches)
            {
                if (!match.IsRegex)
                {
                    continue;
                }

                spans.Clear();
                match.FindAll(value, spans, ctx.Limits, location);
                foreach ((int s, int l) in spans)
                {
                    for (int k = s; k < s + l; k++)
                    {
                        covered[places[k]] = true;
                    }
                }
            }

            reading.Clear();
            places.Clear();
        }

        void Read(Func<int, bool> skip, Func<int, ReadingFlow.MarkState, bool> split)
        {
            int join = 0;
            for (int i = 0; i < flow.Items.Count;)
            {
                int to = i;
                if (startingAt[i] is { } here)
                {
                    foreach (int g in here)
                    {
                        if (groups[g].To > to && skip(g))
                        {
                            to = groups[g].To;
                        }
                    }
                }

                if (to > i)
                {
                    i = to;
                    while (join < joins.Count && joins[join] < i)
                    {
                        join++;
                    }

                    continue;
                }

                ReadingFlow.Item item = flow.Items[i];
                if (item.Kind == ReadingFlow.ItemKind.Break)
                {
                    Flush();
                }
                else if (item.Kind == ReadingFlow.ItemKind.Join)
                {
                    if (split(join++, item.Mark))
                    {
                        Flush();
                    }
                }
                else if (item.Segment.Code == code)
                {
                    for (int k = starts[i]; k < starts[i + 1]; k++)
                    {
                        reading.Append(text[k]);
                        places.Add(k);
                    }
                }

                i++;
            }

            Flush();
        }

        int choices = groups.Count + joins.Count;
        if (choices <= MaxChoices && ctx.TrySpend((long)(text.Length + 1) << choices))
        {
            for (int mask = 0; mask < 1 << choices; mask++)
            {
                Read(g => (mask & (1 << g)) != 0, (j, _) => (mask & (1 << (groups.Count + j))) != 0);
            }

            return Coverage.Every;
        }

        int mixable = 0;
        ulong namespaces = 0;
        bool revisions = false, hidden = false, differs = false, other = false, labelled = false, ruby = false, branches = false;
        foreach (ReadingFlow.Group g in groups)
        {
            switch (g.Kind)
            {
                case ReadingFlow.Alternative.Deleted or ReadingFlow.Alternative.Inserted:
                    revisions = true;
                    break;
                case ReadingFlow.Alternative.Hidden:
                    hidden = true;
                    differs |= !g.Now || !g.Before;
                    break;
                case ReadingFlow.Alternative.Branch:
                    branches = true;
                    namespaces |= g.Requires;
                    foreach (ulong p in g.Prior ?? [])
                    {
                        namespaces |= p;
                    }

                    break;
                case ReadingFlow.Alternative.Ruby:
                    ruby = true;
                    break;
                case ReadingFlow.Alternative.Other:
                    other = true;
                    break;
                case ReadingFlow.Alternative.Label:
                    labelled = true;
                    break;
            }

            mixable += g.Kind is ReadingFlow.Alternative.Hidden or ReadingFlow.Alternative.Label ? 0 : 1;
        }

        foreach (int i in joins)
        {
            ReadingFlow.MarkState mark = flow.Items[i].Mark;
            bool tracked = (mark & (ReadingFlow.MarkState.Deleted | ReadingFlow.MarkState.Inserted)) != 0;
            revisions |= tracked;
            if ((mark & ReadingFlow.MarkState.Hidden) != 0)
            {
                hidden = true;
                differs |= (mark & (ReadingFlow.MarkState.HiddenNow | ReadingFlow.MarkState.HiddenBefore)) != (ReadingFlow.MarkState.HiddenNow | ReadingFlow.MarkState.HiddenBefore);
            }

            mixable += tracked ? 1 : 0;
        }

        // One reader understands a namespace everywhere or nowhere: a view for each set it can understand of those named here.
        bool tooMany = flow.TooManyNamespaces || BitOperations.PopCount(namespaces) > MaxNamespaces;
        var readers = new List<ulong?> { null };
        if (branches)
        {
            if (tooMany)
            {
                readers.Add(0);
                readers.Add(namespaces);
            }
            else
            {
                for (ulong set = namespaces; ; set = (set - 1) & namespaces)
                {
                    readers.Add(set);
                    if (set == 0)
                    {
                        break;
                    }
                }
            }
        }

        // Hidden text: shown; left out as each state formats it; all of it left out that anything may hide.
        int hiddenViews = hidden ? differs ? 3 : 2 : 1;
        foreach (Changes changes in revisions ? [Changes.Accepted, Changes.Rejected, Changes.Shown] : new[] { Changes.Shown })
        {
            // With everything shown, a mark can be read either way.
            for (int joined = 0; joined < (changes == Changes.Shown && joins.Count > 0 ? 2 : 1); joined++)
            {
                for (int view = 0; view < hiddenViews * (other ? 2 : 1) * (labelled ? 2 : 1) * (ruby ? 3 : 1); view++)
                {
                    int without = view % hiddenViews;
                    int rest = view / hiddenViews;
                    bool dropped = other && rest % 2 != 0;
                    rest /= other ? 2 : 1;
                    bool unlabelled = labelled && rest % 2 != 0;
                    int side = ruby ? (rest / (labelled ? 2 : 1)) - 1 : -1;
                    bool earlier = changes == Changes.Rejected;
                    var hiddenMark = earlier ? ReadingFlow.MarkState.HiddenBefore : ReadingFlow.MarkState.HiddenNow;
                    foreach (ulong? reader in readers)
                    {
                        Read(
                            g => groups[g].Kind switch
                            {
                                ReadingFlow.Alternative.Deleted => changes == Changes.Accepted,
                                ReadingFlow.Alternative.Inserted => changes == Changes.Rejected,
                                ReadingFlow.Alternative.Hidden => without == 2 || (without == 1 && (earlier ? groups[g].Before : groups[g].Now)),
                                ReadingFlow.Alternative.Branch => reader is { } understood && !groups[g].TakenBy(understood),
                                ReadingFlow.Alternative.Ruby => side >= 0 && groups[g].Ruby != side,
                                ReadingFlow.Alternative.Label => unlabelled,
                                _ => dropped,
                            },
                            (_, mark) => !(joined == 1
                                || (changes == Changes.Accepted && (mark & ReadingFlow.MarkState.Deleted) != 0)
                                || (changes == Changes.Rejected && (mark & ReadingFlow.MarkState.Inserted) != 0)
                                || (without == 2 && (mark & ReadingFlow.MarkState.Hidden) != 0)
                                || (without == 1 && (mark & hiddenMark) != 0)));
                    }
                }
            }
        }

        return tooMany ? Coverage.Partial : mixable > 1 ? Coverage.Views : Coverage.Every;
    }
}
