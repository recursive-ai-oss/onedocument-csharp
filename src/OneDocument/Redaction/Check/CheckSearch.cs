using System.Linq;
using System.Buffers;
using System.Text;
using System.Text.RegularExpressions;

namespace RecursiveAI.OneDocument.Redaction.Check;

// One piece of a flow of text: what it can read as (usually one string), whether every reader certainly shows it, and, when not, what
// marks it out. A match may run over any piece that is not certain as if it were not there.
internal readonly record struct Piece(string Text, bool Certain, string[]? Features = null, string[]? Alternatives = null, bool Ends = false);

// What is searched for, and how. Literal text is compared in a folded form (quotes, spaces and hyphens of every kind are the same, invisible
// characters are ignored); patterns are matched exactly as they are written.
internal sealed class CheckTerms
{
    // Text this short turns up inside unrelated values, so it has to be the whole of a value.
    private const int SubstringLength = 5;

    private readonly List<(int Index, string Folded, bool IgnoreCase)> _literals = [];
    private readonly List<(int Index, Regex Regex)> _patterns = [];

    public CheckTerms(IReadOnlyList<RedactionMatch> matches, OfficeLimits limits)
    {
        for (int i = 0; i < matches.Count; i++)
        {
            RedactionMatch match = matches[i];
            if (match.IsRegex)
            {
                RegexOptions options = RegexOptions.CultureInvariant | (match.IgnoreCase ? RegexOptions.IgnoreCase : RegexOptions.None);
                _patterns.Add((i, new Regex(match.PatternText, options, TimeSpan.FromMilliseconds(limits.RegexMatchTimeoutMilliseconds))));
            }
            else if (Fold(match.PatternText) is { Length: > 0 } folded)
            {
                _literals.Add((i, folded, match.IgnoreCase));
                Expect(folded);
            }
            else
            {
                Unsearchable.Add(i);
            }
        }
    }

    /// <summary>Gets the matches that are made of invisible characters only, so no search can show they are gone.</summary>
    public List<int> Unsearchable { get; } = [];

    /// <summary>Gets or sets a value saying that some text in the file is shown in another case than it is stored in.</summary>
    public bool CaseTransforms { get; set; }

    /// <summary>
    /// Gets or sets a value saying that what is being searched now can be shown in another case. Properties, data, cells of a
    /// workbook and the like are read as they are stored, whatever the formatting elsewhere in the file says.
    /// </summary>
    public bool CapitalsApply { get; set; }

    /// <summary>Gets or sets a value saying that a style sheet in the file shows some text in lower case.</summary>
    public bool LowerCases { get; set; }

    /// <summary>Gets or sets a value saying that a style sheet in the file shows words with a capital first letter.</summary>
    public bool Capitalizes { get; set; }

    // The forms a reader may see stored text in. Capitals show text in upper case; they do not make its case unimportant.
    private IEnumerable<Func<string, string>> Forms()
    {
        yield return static s => s;
        if (!CapitalsApply)
        {
            yield break;
        }

        if (CaseTransforms)
        {
            yield return static s => s.ToUpperInvariant();
        }

        if (LowerCases)
        {
            yield return static s => s.ToLowerInvariant();
        }

        if (Capitalizes)
        {
            yield return static s => string.Create(s.Length, s, static (to, from) =>
            {
                for (int i = 0; i < from.Length; i++)
                {
                    to[i] = i == 0 || char.IsWhiteSpace(from[i - 1]) || from[i - 1] == '-' ? char.ToUpperInvariant(from[i]) : from[i];
                }
            });
        }
    }

    public bool Any => _literals.Count > 0 || _patterns.Count > 0;

    public bool HasPatterns => _patterns.Count > 0;

    // Whether anything searched for could be what spells says. A regular expression could be anything.
    public bool Could(Func<string, bool> spells) => _patterns.Count > 0 || _literals.Exists(l => spells(l.Folded));

    /// <summary>Gets a value saying that a character of a script other than Latin, punctuation apart, could be part of a match.</summary>
    public bool MayHoldOtherScripts => _patterns.Count > 0 || _literals.Exists(static l => l.Folded.Any(static c => c >= '\u0250' && c is not (>= '\u2000' and <= '\u206F')));

    /// <summary>Gets a value saying that a date, however it is written, could be part of a match.</summary>
    public bool MayHoldDates => _patterns.Count > 0 || _literals.Exists(static l => l.Folded.Any(char.IsDigit));

    /// <summary>Gets a value saying that everything searched for is written in ASCII.</summary>
    public bool PlainAscii => _patterns.Count == 0 && _literals.TrueForAll(static l => System.Text.Ascii.IsValid(l.Folded));

    /// <summary>Gets a value saying that no number or truth value could be what is searched for.</summary>
    public bool OnlyWords => _patterns.Count == 0 && _literals.TrueForAll(static l => l.Folded.Any(char.IsLetter) && !"TRUE".Contains(l.Folded, StringComparison.OrdinalIgnoreCase) && !"FALSE".Contains(l.Folded, StringComparison.OrdinalIgnoreCase));

    // Straight and curly quotes and apostrophes, all spaces and line breaks, and all hyphens are one character each; soft hyphens and
    // other characters without a shape are dropped. Decomposed form, so that an accented letter compares equal however it is stored; an
    // application that runs without globalization data cannot decompose, and there Uncomparable says when that matters.
    public static string Fold(string text)
    {
        bool plain = true;
        foreach (char c in text)
        {
            if (c >= 0x7F || c < 0x20 || c is '`')
            {
                plain = false;
                break;
            }
        }

        if (plain)
        {
            return text;
        }

        string source = text;
        try
        {
            source = text.Normalize(NormalizationForm.FormD);
        }
        catch (ArgumentException)
        {
            // Unpaired surrogates cannot be normalised; they are compared as they are.
        }

        var sb = new StringBuilder(source.Length);
        for (int at = 0; at < source.Length; at++)
        {
            char c = source[at];
            switch (c)
            {
                case '\r' when at + 1 < source.Length && source[at + 1] == '\n':
                    break;
                case '\u2018' or '\u2019' or '\u201A' or '\u201B' or '\u2032' or '\u02BC' or '\uFF07' or '`' or '\u00B4':
                    sb.Append('\'');
                    break;
                case '\u201C' or '\u201D' or '\u201E' or '\u201F' or '\u2033' or '\u00AB' or '\u00BB' or '\uFF02':
                    sb.Append('"');
                    break;
                case '\u2010' or '\u2011' or '\u2012' or '\u2013' or '\u2212' or '\uFE63' or '\uFF0D':
                    sb.Append('-');
                    break;
                case '\u00AD' or '\u200B' or '\u200C' or '\u200D' or '\u200E' or '\u200F' or '\u2060' or '\uFEFF' or '\u034F':
                    break;
                case >= '\u202A' and <= '\u202E':
                case >= '\u2066' and <= '\u2069':
                    break;
                default:
                    sb.Append(char.IsWhiteSpace(c) || c < 0x20 ? ' ' : c);
                    break;
            }
        }

        return sb.ToString();
    }

    private static StringComparison Comparison(bool ignoreCase) => ignoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

    private const int MaximumSteps = 200_000;
    private const int MaximumLength = 2_000;

    // Whether a term, or text a region removed, can be spelled by pieces placed anywhere: the end of one, whole others and the start
    // of a last one, each used once. Spaces are left to the placing and are not compared. False when there are too many ways to try.
    public bool Spelled(IReadOnlyList<string> pieces, Removed removed, Action<int> found, Action copied)
    {
        List<string> runs = [.. pieces.Select(static p => Fold(p).Replace(" ", string.Empty, StringComparison.Ordinal)).Where(static p => p.Length > 0)];
        if (runs.Count < 2)
        {
            return true;
        }

        int total = runs.Sum(static r => r.Length);
        var starts = runs.Select(static (run, at) => (run[0], at)).ToLookup(static r => char.ToUpperInvariant(r.Item1), static r => r.at);
        bool all = true;
        int steps = 0;
        foreach ((int index, string term, bool ignoreCase) in _literals)
        {
            if (Spells(term.Replace(" ", string.Empty, StringComparison.Ordinal), Comparison(ignoreCase)) is true)
            {
                found(index);
            }
        }

        foreach (string value in removed.Values)
        {
            string term = value.Replace(" ", string.Empty, StringComparison.Ordinal);
            if (term.Length >= 3 && Spells(term, StringComparison.OrdinalIgnoreCase) is true)
            {
                copied();
                break;
            }
        }

        return all;

        bool? Spells(string term, StringComparison comparison)
        {
            // Longer than all the pieces together cannot be spelled by them; and one call is made for each piece used.
            if (term.Length > total)
            {
                return false;
            }

            if (term.Length > MaximumLength)
            {
                all = false;
                return false;
            }

            var used = new bool[runs.Count];
            for (int first = 0; first < runs.Count; first++)
            {
                string run = runs[first];
                for (int from = Math.Max(0, run.Length - term.Length + 1); from < run.Length; from++)
                {
                    if (term.AsSpan().StartsWith(run.AsSpan(from), comparison))
                    {
                        used[first] = true;
                        bool rest = Rest(run.Length - from);
                        used[first] = false;
                        if (rest)
                        {
                            return true;
                        }
                    }
                }
            }

            return false;

            bool Rest(int at)
            {
                foreach (int next in starts[char.ToUpperInvariant(term[at])])
                {
                    if (used[next])
                    {
                        continue;
                    }

                    if (++steps > MaximumSteps)
                    {
                        all = false;
                        return false;
                    }

                    ReadOnlySpan<char> left = term.AsSpan(at);
                    if (runs[next].AsSpan().StartsWith(left, comparison))
                    {
                        return true;
                    }

                    if (left.StartsWith(runs[next], comparison))
                    {
                        used[next] = true;
                        bool rest = Rest(at + runs[next].Length);
                        used[next] = false;
                        if (rest)
                        {
                            return true;
                        }
                    }
                }

                return false;
            }
        }
    }

    private static readonly bool Decomposes = "\u00E9".Normalize(NormalizationForm.FormD).Length == 2;

    /// <summary>Gets a value saying that text was met that may spell an accented match in the other form, which cannot be compared here.</summary>
    public bool Uncomparable { get; private set; }

    private bool _accented;
    private bool _marked;

    // What is searched for: the matches, and what regions removed.
    public void Expect(string term)
    {
        if (Decomposes)
        {
            return;
        }

        foreach (char c in term)
        {
            _marked |= c is >= '\u0300' and <= '\u036F' or >= '\u1100' and <= '\u11FF' or '\u3099' or '\u309A';
            _accented |= Composed(c);
        }
    }

    // A letter that may also be written as a letter and marks (the Unicode character database's canonical decompositions).
    private static bool Composed(char c) => c switch
    {
        '\u00C6' or '\u00D0' or '\u00D7' or '\u00D8' or '\u00DE' or '\u00DF' or '\u00E6' or '\u00F0' or '\u00F7' or '\u00F8' or '\u00FE' => false,
        >= '\u00C0' and <= '\u024F' or >= '\u1E00' and <= '\u1FFF' or >= '\u3040' and <= '\u30FF' or >= '\uAC00' and <= '\uD7A3' => true,
        >= '\u0386' and <= '\u0390' or >= '\u03AA' and <= '\u03B0' or >= '\u03CA' and <= '\u03CE' => true,
        '\u0400' or '\u0401' or '\u0403' or '\u0407' or '\u040C' or '\u040D' or '\u040E' or '\u0419' or '\u0439' or '\u0450' or '\u0451' or '\u0453' or '\u0457' or '\u045C' or '\u045D' or '\u045E' => true,
        _ => c is >= '\u0476' and <= '\u0477' or >= '\u04C1' and <= '\u04C2' or >= '\u04D0' and <= '\u04FF',
    };

    private void Watch(string text)
    {
        if (Decomposes || Uncomparable || (!_accented && !_marked))
        {
            return;
        }

        foreach (char c in text)
        {
            Uncomparable |= (_accented && c is >= '\u0300' and <= '\u036F' or >= '\u1100' and <= '\u11FF' or '\u3099' or '\u309A') || (_marked && Composed(c));
        }
    }

    // Calls found once for each match the string contains.
    public void Search(string text, Action<int> found)
    {
        if (text.Length == 0)
        {
            return;
        }

        Watch(text);

        if (_literals.Count > 0)
        {
            string folded = Fold(text);
            foreach ((int index, string term, bool ignoreCase) in _literals)
            {
                StringComparison comparison = Comparison(ignoreCase);
                if (Forms().Any(form => form(folded).Contains(term, comparison)))
                {
                    found(index);
                }
            }
        }

        foreach ((int index, Regex regex) in _patterns)
        {
            if (Forms().Any(form => regex.IsMatch(form(text))))
            {
                found(index);
            }
        }
    }

    // A flow of pieces. Literal text is found across any choice of the uncertain pieces. Patterns cannot be, so they are tried on a
    // bounded set of views: everything, only what is certain, and with and without each thing that marks pieces as uncertain.
    public void SearchFlow(IReadOnlyList<Piece> pieces, Action<int> found)
    {
        if (pieces.Count == 0)
        {
            return;
        }

        foreach (Piece p in pieces)
        {
            Watch(p.Text);
        }

        bool grouped = pieces.Any(static p => p.Features is { } f && f.Any(IsGroup));
        foreach ((int index, string term, bool ignoreCase) in _literals)
        {
            StringComparison comparison = Comparison(ignoreCase);
            if (Forms().Any(form => grouped ? ReachesTogether(pieces, term, comparison, form) : Reaches(pieces, term, comparison, form)))
            {
                found(index);
            }
        }

        if (_patterns.Count == 0)
        {
            return;
        }

        void Try(string view)
        {
            foreach ((int index, Regex regex) in _patterns)
            {
                if (Forms().Any(form => regex.IsMatch(form(view))))
                {
                    found(index);
                }
            }
        }

        IReadOnlyList<Piece> plain = Ungrouped(pieces);
        Views(plain, Try);

        // Every choice of the uncertain stretches: over the whole flow where that is not too much to build, else paragraph by paragraph.
        if (!Mixtures(plain, Try))
        {
            var paragraph = new List<Piece>();
            bool every = true;
            foreach (Piece p in plain)
            {
                paragraph.Add(p);
                if (p.Ends)
                {
                    every &= Mixtures(paragraph, Try);
                    paragraph.Clear();
                }
            }

            every &= Mixtures(paragraph, Try);
            MixturesNotTried |= !every;
        }
    }

    // What a flow can be read as when it is taken for text that stands somewhere, not searched for one match: each of its paragraphs in
    // every reading a person can choose, and the paragraphs run together. The readings are handed on one by one and none is kept.
    public void Readings(IReadOnlyList<Piece> flow, Action<string> found)
    {
        var paragraph = new List<Piece>();
        var all = new StringBuilder();
        var certain = new StringBuilder();
        foreach (Piece p in Ungrouped(flow))
        {
            all.Append(p.Text);
            if (p.Certain)
            {
                certain.Append(p.Text);
            }

            if (p.Ends)
            {
                Take();
            }
            else
            {
                paragraph.Add(p);
            }
        }

        Take();
        found(all.ToString());
        found(certain.ToString());

        void Take()
        {
            if (paragraph.Count > 0)
            {
                Views(paragraph, found);
                found(string.Concat(paragraph.Where(static p => p.Certain).Select(static p => p.Text)));
                paragraph.Clear();
            }
        }
    }

    // The marks of what goes together do not tell one reading from another.
    private static IReadOnlyList<Piece> Ungrouped(IReadOnlyList<Piece> pieces) => pieces.Any(static p => p.Features is { } f && f.Any(IsGroup))
        ? [.. pieces.Select(static p => p.Features is null ? p : p with { Features = [.. p.Features.Where(static f => !IsGroup(f))] })]
        : pieces;

    private const int MaximumGroups = 8;

    // How many characters the many readings of one flow may take to build, one reading at a time.
    private const long MixtureLimit = 64_000_000;
    private const long ViewLimit = 256_000_000;

    /// <summary>Gets a value saying that a pattern was not tried with every choice of the uncertain stretches of some flow.</summary>
    public bool MixturesNotTried { get; private set; }

    /// <summary>Gets a value saying that there were more readings of some flow than are tried.</summary>
    public bool ViewsCapped { get; private set; }

    // Builds the reading that takes these pieces and hands it on, unless the same pieces were taken before.
    private static void Build(IReadOnlyList<Piece> pieces, Func<Piece, int, bool> take, string? label, HashSet<ulong> seen, StringBuilder sb, Action<string> found)
    {
        sb.Clear();
        ulong key = 14695981039346656037;
        for (int i = 0; i < pieces.Count; i++)
        {
            Piece p = pieces[i];
            bool taken = take(p, i);
            bool other = taken && label is not null && p.Alternatives is not null && p.Alternatives.Contains(label, StringComparer.Ordinal);
            key = (key ^ (other ? 2u : taken ? 1u : 0u)) * 1099511628211;
            if (other)
            {
                foreach (char c in label!)
                {
                    key = (key ^ c) * 1099511628211;
                }

                sb.Append(label);
            }
            else if (taken)
            {
                sb.Append(p.Text);
            }
        }

        if (seen.Add(key))
        {
            found(sb.ToString());
        }
    }

    private static bool IsRevision(string feature) => feature is "del" or "ins" or "moveFrom" or "moveTo";

    private static bool IsFormat(string feature) => feature is "style" or "table-style" or "inherited-format" || feature.StartsWith("format:", StringComparison.Ordinal);

    // The readings a person can choose: everything; tracked changes accepted, rejected or shown, hidden text and field codes in or out,
    // each alternate branch; without each other thing that marks pieces; and with each thing a piece may read as instead.
    private void Views(IReadOnlyList<Piece> pieces, Action<string> found)
    {
        var seen = new HashSet<ulong>();
        var sb = new StringBuilder();
        var features = new HashSet<string>(StringComparer.Ordinal);
        var labels = new HashSet<string>(StringComparer.Ordinal);
        long length = 0;
        bool uncertain = false;
        foreach (Piece p in pieces)
        {
            features.UnionWith(p.Features ?? []);
            labels.UnionWith(p.Alternatives ?? []);
            length += p.Text.Length;
            uncertain |= !p.Certain;
        }

        Build(pieces, static (_, _) => true, null, seen, sb, found);
        if (!uncertain && features.Count == 0)
        {
            return;
        }

        foreach (string[] revision in (string[][])[[], ["del", "moveFrom"], ["ins", "moveTo"]])
        {
            foreach (string[] branch in (string[][])[[], ["mc:Choice"], ["mc:Fallback"]])
            {
                for (int shown = 0; shown < 4; shown++)
                {
                    bool noHidden = (shown & 1) != 0, noCodes = (shown & 2) != 0;
                    Build(pieces, (p, _) => p.Features is null || !p.Features.Any(f => revision.Contains(f) || branch.Contains(f)
                        || (noHidden && IsFormat(f)) || (noCodes && f == "field-code")), null, seen, sb, found);
                }
            }
        }

        long used = 0;
        foreach (string feature in features)
        {
            if ((used += length) > ViewLimit)
            {
                ViewsCapped = true;
                break;
            }

            Build(pieces, (p, _) => p.Features is null || Array.IndexOf(p.Features, feature) < 0, null, seen, sb, found);
        }

        used = 0;
        foreach (string label in labels)
        {
            if ((used += 2 * length) > ViewLimit)
            {
                ViewsCapped = true;
                break;
            }

            Build(pieces, static (_, _) => true, label, seen, sb, found);
            Build(pieces, static (p, _) => p.Alternatives is not null || p.Features is null || !p.Features.Any(static f => f is "del" or "moveFrom" or "field-code" || IsFormat(f)), label, seen, sb, found);
        }
    }

    // Alternate branches, hidden and oddly formatted stretches: every choice of them where they are few, with tracked changes shown,
    // accepted and rejected. False when they are too many, or the flow too long, to try them all.
    private static bool Mixtures(IReadOnlyList<Piece> pieces, Action<string> found)
    {
        var group = new int[pieces.Count];
        int groups = 0;
        long length = 0;
        for (int i = 0; i < pieces.Count; i++)
        {
            Piece p = pieces[i];
            length += p.Text.Length;
            if (p.Certain)
            {
                group[i] = -1;
            }
            else
            {
                bool same = i > 0 && !pieces[i - 1].Certain && (p.Features ?? []).AsSpan().SequenceEqual(pieces[i - 1].Features ?? []);
                group[i] = same ? group[i - 1] : groups++;
            }
        }

        var seen = new HashSet<ulong>();
        var sb = new StringBuilder();
        bool every = true;
        foreach (string[] revision in (string[][])[[], ["del", "moveFrom"], ["ins", "moveTo"]])
        {
            var choosable = new int[pieces.Count];
            int count = 0;
            for (int i = 0; i < pieces.Count && count <= MaximumGroups; i++)
            {
                Piece p = pieces[i];
                bool choose = !p.Certain && p.Features is { } f && f.Any(static x => !IsRevision(x));
                if (!choose)
                {
                    choosable[i] = -1;
                }
                else
                {
                    bool same = i > 0 && choosable[i - 1] >= 0 && group[i] == group[i - 1];
                    choosable[i] = same ? choosable[i - 1] : count++;
                }
            }

            if (count == 0)
            {
                continue;
            }

            if (count > MaximumGroups || (length << count) * 3 > MixtureLimit)
            {
                every = false;
                continue;
            }

            for (int choice = 0; choice < 1 << count; choice++)
            {
                Build(pieces, (p, i) => (p.Features is null || !p.Features.Any(x => revision.Contains(x))) && (choosable[i] < 0 || (choice & (1 << choosable[i])) != 0), null, seen, sb, found);
            }
        }

        return every;
    }

    // Whether a list label could be part of what is searched for.
    public bool Concerns(string label)
    {
        if (_patterns.Count > 0)
        {
            return true;
        }

        string folded = Fold(label).Trim();
        return folded.Length > 0 && _literals.Exists(l => l.Folded.Contains(folded, StringComparison.OrdinalIgnoreCase)
            || folded.Contains(l.Folded, StringComparison.OrdinalIgnoreCase)
            || Enumerable.Range(0, folded.Length).Any(at => l.Folded.StartsWith(folded[at..], StringComparison.OrdinalIgnoreCase)));
    }

    // Whether the term can be read from the pieces: the end of one, then whole pieces (uncertain ones taken or left), then the start of one.
    // The states are the lengths of the term read so far.
    private static bool Reaches(IReadOnlyList<Piece> pieces, string term, StringComparison comparison, Func<string, string> form)
    {
        int m = term.Length;
        var states = new HashSet<int>();
        var next = new HashSet<int>();
        foreach (Piece piece in pieces)
        {
            next.Clear();
            if (!piece.Certain)
            {
                next.UnionWith(states);
            }

            int choices = 1 + (piece.Alternatives?.Length ?? 0);
            for (int choice = 0; choice < choices; choice++)
            {
                string text = form(Fold(choice == 0 ? piece.Text : piece.Alternatives![choice - 1]));
                if (text.Length == 0)
                {
                    next.UnionWith(states);
                    continue;
                }

                foreach (int k in states)
                {
                    int rest = m - k;
                    if (text.Length >= rest)
                    {
                        if (text.AsSpan(0, rest).Equals(term.AsSpan(k), comparison))
                        {
                            return true;
                        }
                    }
                    else if (term.AsSpan(k, text.Length).Equals(text, comparison))
                    {
                        next.Add(k + text.Length);
                    }
                }

                if (text.Contains(term, comparison))
                {
                    return true;
                }

                // Every end of the piece that starts the term.
                char first = term[0];
                for (int at = Math.Max(0, text.Length - m + 1); at < text.Length; at++)
                {
                    if ((text[at] == first || (comparison == StringComparison.OrdinalIgnoreCase && char.ToUpperInvariant(text[at]) == char.ToUpperInvariant(first)))
                        && term.AsSpan(0, text.Length - at).Equals(text.AsSpan(at), comparison))
                    {
                        next.Add(text.Length - at);
                    }
                }
            }

            (states, next) = (next, states);
        }

        return false;
    }

    private static bool IsGroup(string feature) => feature[0] == '#';

    // Features whose pieces are all read or all passed over, as the group mark beside them says.
    private static bool IsGrouped(string feature) => IsGroup(feature) || feature.StartsWith("mc:", StringComparison.Ordinal);

    private const int MaximumStates = 1024;

    // As Reaches, for a flow holding pieces that go together: a reading takes all the pieces of a group or none. A state is the
    // length of the term read so far and what has been decided about groups still to come. Where there are too many states to
    // follow, every piece is taken or left on its own, which finds more.
    private static bool ReachesTogether(IReadOnlyList<Piece> pieces, string term, StringComparison comparison, Func<string, string> form)
    {
        var numbers = new Dictionary<string, int>(StringComparer.Ordinal);
        var last = new List<int>();
        var groups = new int[pieces.Count][];
        var loose = new bool[pieces.Count];
        for (int i = 0; i < pieces.Count; i++)
        {
            var own = new List<int>(2);
            string[] features = pieces[i].Features ?? [];
            bool formatGroup = features.Any(static f => f.StartsWith("#f", StringComparison.Ordinal));
            foreach (string feature in features)
            {
                if (IsGroup(feature))
                {
                    if (!numbers.TryGetValue(feature, out int number))
                    {
                        numbers[feature] = number = last.Count;
                        last.Add(i);
                    }

                    last[number] = i;
                    own.Add(number);
                }
                else if (!IsGrouped(feature) && !(formatGroup && (feature == "style" || feature.StartsWith("format:", StringComparison.Ordinal))))
                {
                    loose[i] = true;
                }
            }

            groups[i] = [.. own];
        }

        if (last.Count >= 0x7000)
        {
            return Reaches(pieces, term, comparison, form);
        }

        // What is decided is one character for each group: its number, doubled, and whether it is read.
        static char Mark(int group, bool read) => (char)((group * 2) + (read ? 1 : 0) + 1);
        int m = term.Length;
        var states = new HashSet<(int Length, string Decided)>();
        var next = new HashSet<(int Length, string Decided)>();
        for (int i = 0; i < pieces.Count; i++)
        {
            Piece piece = pieces[i];
            int[] own = groups[i];
            next.Clear();

            // The decisions after this piece, with what no later piece asks about forgotten.
            string Keep(string decided) => string.Concat(decided.Where(c => last[(c - 1) / 2] > i));
            string? Read(string decided)
            {
                foreach (int g in own)
                {
                    if (decided.Contains(Mark(g, false), StringComparison.Ordinal))
                    {
                        return null;
                    }

                    if (!decided.Contains(Mark(g, true), StringComparison.Ordinal))
                    {
                        decided = string.Concat(decided.Append(Mark(g, true)).Order());
                    }
                }

                return Keep(decided);
            }

            foreach ((int k, string decided) in states)
            {
                if (piece.Certain)
                {
                    continue;
                }

                if (loose[i] || own.Length == 0 || own.Any(g => decided.Contains(Mark(g, false), StringComparison.Ordinal)))
                {
                    next.Add((k, Keep(decided)));
                    continue;
                }

                foreach (int g in own)
                {
                    if (!decided.Contains(Mark(g, true), StringComparison.Ordinal))
                    {
                        next.Add((k, Keep(string.Concat(decided.Append(Mark(g, false)).Order()))));
                    }
                }
            }

            int choices = 1 + (piece.Alternatives?.Length ?? 0);
            for (int choice = 0; choice < choices; choice++)
            {
                string text = form(Fold(choice == 0 ? piece.Text : piece.Alternatives![choice - 1]));
                if (text.Length == 0)
                {
                    foreach ((int k, string decided) in states)
                    {
                        next.Add((k, Keep(decided)));
                    }

                    continue;
                }

                foreach ((int k, string decided) in states)
                {
                    if (Read(decided) is not { } taken)
                    {
                        continue;
                    }

                    int rest = m - k;
                    if (text.Length >= rest)
                    {
                        if (text.AsSpan(0, rest).Equals(term.AsSpan(k), comparison))
                        {
                            return true;
                        }
                    }
                    else if (term.AsSpan(k, text.Length).Equals(text, comparison))
                    {
                        next.Add((k + text.Length, taken));
                    }
                }

                if (text.Contains(term, comparison))
                {
                    return true;
                }

                string begun = Read(string.Empty)!;
                for (int at = Math.Max(0, text.Length - m + 1); at < text.Length; at++)
                {
                    if (term.AsSpan(0, text.Length - at).Equals(text.AsSpan(at), comparison))
                    {
                        next.Add((text.Length - at, begun));
                    }
                }
            }

            if (next.Count > MaximumStates)
            {
                return Reaches(pieces, term, comparison, form);
            }

            (states, next) = (next, states);
        }

        return false;
    }

    // Text a region removed. Long values are looked for inside other text; short ones only as a whole value.
    // Letter case is evened out whatever the matches say: a name in capitals in a header is a copy of the name.
    internal sealed class Removed
    {
        private readonly HashSet<string> _whole = new(StringComparer.OrdinalIgnoreCase);
        // Values of three to five characters, which also count where they stand as whole words.
        private readonly HashSet<string> _short = new(StringComparer.OrdinalIgnoreCase);

        public IEnumerable<string> Values => _whole;
        // The lengths of the long values that begin with each stretch of five characters.
        private readonly Dictionary<string, HashSet<int>> _long = new(StringComparer.OrdinalIgnoreCase);

        public void Add(string value)
        {
            string folded = Fold(value).Trim();
            // "<#>" in angle quotes is what PowerPoint stores for a slide number; it is nobody's text.
            if (folded.Length == 0 || IsMark(folded) || folded == "\u2039#\u203A" || !_whole.Add(folded))
            {
                return;
            }

            if (folded.Length is >= 3 and <= SubstringLength)
            {
                _short.Add(folded);
            }

            if (folded.Length > SubstringLength)
            {
                string key = folded[..SubstringLength];
                if (!_long.TryGetValue(key, out HashSet<int>? lengths))
                {
                    _long[key] = lengths = [];
                }

                lengths.Add(folded.Length);
            }
        }

        private static bool IsMark(string value)
        {
            foreach (char c in value)
            {
                if (c is not ('\u2588' or ' '))
                {
                    return false;
                }
            }

            return true;
        }

        public int Count => _whole.Count;

        // A value of one or two characters counts only where it is all of a text, so its copies are not judged.
        public bool HoldsSlight => _whole.Any(static v => v.Length <= 2);

        public bool MayHoldDates => _whole.Any(static v => v.Any(char.IsDigit));

        public bool PlainAscii => _whole.All(static v => System.Text.Ascii.IsValid(v));

        public bool FoundIn(string text) => FoundIn(text, out _);

        // slight: the only thing found is a value too short to tell from chance. words: short values are also looked for as words
        // inside the text, not only as all of it.
        public bool FoundIn(string text, out bool slight, bool words = true)
        {
            slight = false;
            if (_whole.Count == 0 || text.Length == 0)
            {
                return false;
            }

            string folded = Fold(text).Trim();
            if (_whole.Contains(folded))
            {
                slight = folded.Length <= 2;
                return true;
            }

            if (words && _short.Count > 0 && HoldsWord(folded))
            {
                return true;
            }

            if (_long.Count == 0 || folded.Length < SubstringLength)
            {
                return false;
            }

            Dictionary<string, HashSet<int>>.AlternateLookup<ReadOnlySpan<char>> starts = _long.GetAlternateLookup<ReadOnlySpan<char>>();
            HashSet<string>.AlternateLookup<ReadOnlySpan<char>> values = _whole.GetAlternateLookup<ReadOnlySpan<char>>();
            for (int at = 0; at + SubstringLength <= folded.Length; at++)
            {
                if (starts.TryGetValue(folded.AsSpan(at, SubstringLength), out HashSet<int>? lengths))
                {
                    foreach (int length in lengths)
                    {
                        if (at + length <= folded.Length && values.Contains(folded.AsSpan(at, length)) && !CutsNumber(folded, at, length))
                        {
                            return true;
                        }
                    }
                }
            }

            return false;
        }

        private bool HoldsWord(string text)
        {
            HashSet<string>.AlternateLookup<ReadOnlySpan<char>> values = _short.GetAlternateLookup<ReadOnlySpan<char>>();
            for (int at = 0; at + 3 <= text.Length; at++)
            {
                if (at > 0 && Continues(text[at - 1], text[at]))
                {
                    continue;
                }

                for (int length = 3; length <= SubstringLength && at + length <= text.Length; length++)
                {
                    if ((at + length == text.Length || !Continues(text[at + length - 1], text[at + length])) && values.Contains(text.AsSpan(at, length)))
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        // Whether two characters side by side belong to one word. Chinese and Japanese are written without spaces between words.
        private static bool Continues(char left, char right) =>
            (char.IsLetterOrDigit(left) || char.GetUnicodeCategory(left) == System.Globalization.UnicodeCategory.NonSpacingMark)
            && (char.IsLetterOrDigit(right) || char.GetUnicodeCategory(right) == System.Globalization.UnicodeCategory.NonSpacingMark)
            && left is < '\u2E80' or >= '\uAC00' && right is < '\u2E80' or >= '\uAC00';

        // "12345" inside "9912345" is another number, not a copy.
        private static bool CutsNumber(string text, int at, int length) =>
            (char.IsAsciiDigit(text[at]) && at > 0 && char.IsAsciiDigit(text[at - 1]))
            || (char.IsAsciiDigit(text[at + length - 1]) && at + length < text.Length && char.IsAsciiDigit(text[at + length]));
    }
}
