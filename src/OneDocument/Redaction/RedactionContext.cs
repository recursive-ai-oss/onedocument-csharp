using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// The state one operation shares: the plan, the report, and the marks written so far.
internal sealed class RedactionContext
{
    private readonly Dictionary<string, string> _identifierMarks = new(StringComparer.Ordinal);
    private readonly List<(int Start, int Length, int Match)> _scratch = [];
    private readonly List<(int Start, int Length)> _found = [];

    private long _readingCharacters = 1 << 26;

    public RedactionContext(RedactionPlan plan, RedactionReport report, OfficeLimits limits)
    {
        Plan = plan;
        Report = report;
        Limits = limits;
    }

    public RedactionPlan Plan { get; }

    public RedactionReport Report { get; }

    public OfficeLimits Limits { get; }

    // The list labels of the outermost package as it is being read; null when there are none.
    public TextExtraction.IListLabelSource? Labels { get; set; }

    // The label of each paragraph of a part, looked up where it starts in the stored bytes and handed to the same paragraph of the
    // document as it is now (only text may differ between the two).
    public Func<MarkupNode, string?>? LabelsFor(string part, MarkupDocument stored, MarkupDocument current)
    {
        if (Labels is not { } source)
        {
            return null;
        }

        var labels = new Dictionary<MarkupNode, string>();
        foreach ((MarkupNode was, MarkupNode now) in RedactionSupport.Descendants(stored.Root).Where(IsParagraph).Zip(RedactionSupport.Descendants(current.Root).Where(IsParagraph)))
        {
            if (was.SourceStart >= 0 && source.LabelFor(part, was.SourceStart) is { } label)
            {
                labels[now] = label;
            }
        }

        return labels.Count == 0 ? null : p => labels.GetValueOrDefault(p);

        static bool IsParagraph(MarkupNode e) => e.LocalNameString == "p" && Ns.Classify(e.NamespaceUriBytes) is NsKind.Wml or NsKind.Dml;
    }

    // Every mark written; the verifier ignores matches that lie inside one (a pattern such as ".+" matches its own mark).
    public HashSet<string> Marks { get; } = new(StringComparer.Ordinal);

    // Parts something was removed from, as their report locations.
    public HashSet<string> ChangedParts { get; } = new(StringComparer.OrdinalIgnoreCase);

    // Does a match show in this text? Marks the redaction wrote do not count.
    public bool Matches(string text) => Find(text) >= 0;

    // The index of the first match that shows in this text, or -1.
    public int Find(string text)
    {
        var spans = new List<(int Start, int Length)>();
        for (int i = 0; i < Plan.Matches.Count; i++)
        {
            spans.Clear();
            Plan.Matches[i].FindAll(text, spans, Limits, "check");
            if (spans.Exists(span => !Marks.Any(mark => InMark(text, mark, span.Start, span.Length))))
            {
                return i;
            }
        }

        return -1;

        static bool InMark(string text, string mark, int start, int length)
        {
            // Only a mark that starts close enough can hold the span; a long text is not searched from the start each time.
            int from = Math.Max(0, start + length - mark.Length);
            int to = Math.Min(text.Length, start + mark.Length);
            return from < to && text.AsSpan(from, to - from).IndexOf(mark, StringComparison.Ordinal) >= 0;
        }
    }

    // The characters one operation may write out to try readings one by one.
    public bool TrySpend(long characters)
    {
        if (characters > _readingCharacters)
        {
            return false;
        }

        _readingCharacters -= characters;
        return true;
    }

    public string Mark(string removed, bool identifier)
    {
        if (identifier)
        {
            if (!_identifierMarks.TryGetValue(removed, out string? mark))
            {
                mark = "REDACTED" + LetterCode(_identifierMarks.Count);
                _identifierMarks[removed] = mark;
                Marks.Add(mark);
            }

            return mark;
        }

        RedactionOptions o = Plan.Options;
        string text = o.Mark;
        if (text.Length == 0)
        {
            text = "\u2588";
        }

        if (text.Length == 1)
        {
            int n = o.HideLength ? Math.Max(1, o.HiddenLength) : removed.Length;
            text = new string(text[0], n);
        }

        Marks.Add(text);
        return text;
    }

    // The mark for a removed region, which has no text to take a length from.
    public string RegionMark() => Mark(new string('x', Math.Max(1, Plan.Options.HiddenLength)), false);

    // 0 -> A, 25 -> Z, 26 -> AA. Letters only, so a digit pattern never matches a mark.
    private static string LetterCode(int n)
    {
        var sb = new StringBuilder();
        n++;
        while (n > 0)
        {
            n--;
            sb.Insert(0, (char)('A' + (n % 26)));
            n /= 26;
        }

        return sb.ToString();
    }

    // Finds the spans of every match in the text, merged where they overlap. Returns false when there are none.
    public bool FindSpans(string input, string location, List<(int Start, int Length)> merged, bool literalOnly = false)
    {
        merged.Clear();
        _scratch.Clear();
        for (int i = 0; i < Plan.Matches.Count; i++)
        {
            _found.Clear();
            if (literalOnly && Plan.Matches[i].IsRegex)
            {
                continue;
            }

            Plan.Matches[i].FindAll(input, _found, Limits, location);
            foreach ((int s, int l) in _found)
            {
                if (!Plan.Matches[i].IsRegex)
                {
                    NoteVariants(i, input.AsSpan(s, l), location);
                }

                _scratch.Add((s, l, i));
            }
        }

        if (_scratch.Count == 0)
        {
            return false;
        }

        _scratch.Sort(static (a, b) => a.Start != b.Start ? a.Start.CompareTo(b.Start) : b.Length.CompareTo(a.Length));
        int start = _scratch[0].Start;
        int end = start + _scratch[0].Length;
        for (int i = 1; i < _scratch.Count; i++)
        {
            if (_scratch[i].Start <= end)
            {
                end = Math.Max(end, _scratch[i].Start + _scratch[i].Length);
            }
            else
            {
                merged.Add((start, end - start));
                start = _scratch[i].Start;
                end = start + _scratch[i].Length;
            }
        }

        merged.Add((start, end - start));
        return true;
    }

    // Reports where text that was taken is not written as the search text is.
    public void NoteVariants(int match, ReadOnlySpan<char> found, string location)
    {
        string literal = Plan.Matches[match].PatternText;
        foreach (char c in found)
        {
            if (literal.Contains(c))
            {
                continue;
            }

            if (c == Typography.SoftHyphen)
            {
                Report.Variant(location, match, "a soft hyphen (U+00AD) was passed over");
                continue;
            }

            foreach (char wanted in literal)
            {
                if (wanted != c && Typography.Fold(wanted) == Typography.Fold(c))
                {
                    Report.Variant(location, match, $"U+{(int)c:X4} was taken for U+{(int)wanted:X4}");
                    break;
                }
            }
        }

        if (literal.Contains(Typography.SoftHyphen) && !found.Contains(Typography.SoftHyphen))
        {
            Report.Variant(location, match, "the soft hyphen (U+00AD) of the search text is not there");
        }
    }

    // Replaces every match in one string. Returns the number of replacements.
    // Whether any search finds something in the text; nothing is recorded.
    public bool Touches(string text, string location)
    {
        _found.Clear();
        foreach (RedactionMatch match in Plan.Matches)
        {
            match.FindAll(text, _found, Limits, location);
            if (_found.Count > 0)
            {
                return true;
            }
        }

        return false;
    }

    // Characters marked in keep are the format's own; a match that touches one is left for the search for survivors to report.
    public int Apply(string input, bool identifier, string location, out string result, bool[]? keep = null)
    {
        var spans = new List<(int Start, int Length)>();
        bool found = FindSpans(input, location, spans);
        if (found && keep is not null)
        {
            spans.RemoveAll(span => keep.AsSpan(span.Start, span.Length).Contains(true));
        }

        if (!found || spans.Count == 0)
        {
            result = input;
            return 0;
        }

        var sb = new StringBuilder(input.Length);
        int at = 0;
        foreach ((int s, int l) in spans)
        {
            sb.Append(input, at, s - at);
            sb.Append(Mark(input.Substring(s, l), identifier));
            at = s + l;
        }

        sb.Append(input, at, input.Length - at);
        result = sb.ToString();
        return spans.Count;
    }
}
