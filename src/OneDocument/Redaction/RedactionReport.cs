namespace RecursiveAI.OneDocument.Redaction;

/// <summary>Something the operation removed or replaced: where, what kind of place, and how many matches or items.</summary>
/// <param name="Category">The kind of place (<c>body</c>, <c>comments</c>, <c>chart-cache</c>, <c>shared-strings</c>, <c>hyperlink-target</c>, <c>region</c>, <c>thumbnail</c>, …; see docs/redaction.md).</param>
/// <param name="Location">The part (and nested package) it was in.</param>
/// <param name="Count">How many replacements or removals.</param>
public readonly record struct RedactedItem(string Category, string Location, int Count);

/// <summary>Something the operation could not remove, content it could not look into, or a note about how it matched. Never carries the removed text.</summary>
/// <param name="Code">A stable code, <c>redaction.problem</c> (see docs/redaction.md).</param>
/// <param name="Location">The part, entry or relationship it concerns.</param>
/// <param name="Message">A description.</param>
public readonly record struct RedactionGap(string Code, string Location, string Message);

/// <summary>A place where a match was still found after writing. Never carries the matched text.</summary>
/// <param name="Location">The entry and the kind of place (<c>text</c>, <c>attribute</c>, <c>raw</c>, <c>name</c>).</param>
/// <param name="MatchIndex">The index of the match in <see cref="RedactionPlan.Matches"/>.</param>
public readonly record struct RedactionSurvivor(string Location, int MatchIndex);

/// <summary>What the operation did, what it could not do, and whether re-extraction found anything left.</summary>
public sealed class RedactionReport
{
    private readonly List<RedactedItem> _items = [];
    private readonly List<RedactionGap> _gaps = [];
    private readonly List<RedactionSurvivor> _survivors = [];
    private readonly HashSet<(string Code, string Location)> _unchecked = [];
    private readonly HashSet<string> _mixtures = new(StringComparer.Ordinal);
    private readonly HashSet<(string Location, int Match, string Difference)> _variants = [];

    /// <summary>Gets everything removed, one entry per part and category.</summary>
    public IReadOnlyList<RedactedItem> Items => _items;

    /// <summary>Gets what could not be removed or looked into, and notes such as <c>redaction.typographic-variant</c>; see <see cref="Verified"/>.</summary>
    public IReadOnlyList<RedactionGap> Gaps => _gaps;

    /// <summary>Gets what the verification found; empty when verified.</summary>
    public IReadOnlyList<RedactionSurvivor> Survivors => _survivors;

    /// <summary>Gets a value that says whether verification ran.</summary>
    public bool VerificationRan { get; internal set; }

    /// <summary>
    /// Gets a value that says the redacted text (a literal match, or what a region removed), compared after evening out letter case (for a
    /// literal match only where the search ignores case; for what a region removed always), kinds of spaces, quotes and hyphens, and composed
    /// and decomposed accented characters, appears in no part of the saved file, copies in headers, notes, comments, properties and caches
    /// included, and every part that could not be read makes the file not verified; a regular expression is matched exactly as written.
    /// </summary>
    /// <remarks>
    /// Text inside ordinary pictures, audio and video is not read (<c>redaction.not-read</c> lists them). The same fact in another form, such as a
    /// date written another way, is not covered. A region's text of one or two characters is not judged (<c>redaction.region-short-values</c>), and
    /// of three to five characters counts where it stands as whole words. False when verification did not run; see <see cref="Survivors"/> and
    /// <see cref="Gaps"/> for the places.
    /// </remarks>
    public bool Verified => VerificationRan && _survivors.Count == 0 && _unchecked.Count == 0;

    /// <summary>Gets the format that was written. Legacy and other inputs are redacted through the hub and written as OOXML; the original binary is never edited.</summary>
    public OfficeFormat OutputFormat { get; internal set; }

    /// <summary>Gets a value that says whether the output format differs from the input's (a conversion happened).</summary>
    public bool Converted { get; internal set; }

    /// <summary>Gets the total of all item counts.</summary>
    public int TotalReplacements
    {
        get
        {
            int total = 0;
            foreach (RedactedItem item in _items)
            {
                total += item.Count;
            }

            return total;
        }
    }

    internal void Add(string category, string location, int count)
    {
        if (count > 0)
        {
            _items.Add(new RedactedItem(category, location, count));
        }
    }

    internal void Gap(string code, string location, string message)
    {
        _gaps.Add(new RedactionGap(code, location, message));

        // What the caller asked to have removed is still there.
        // The same holds for values a region leaves elsewhere and for an embedded file that cannot be opened.
        if (code is "redaction.region-failed" or "redaction.region-not-applicable" or "redaction.pivot-cache-source"
            or "redaction.shared-formula-extent" or "redaction.embedded-package")
        {
            _unchecked.Add((code, location));
        }
    }

    // Something that may hold a match and could not be checked, so the output is not verified.
    internal void Unchecked(string code, string location, string message)
    {
        if (_unchecked.Add((code, location)))
        {
            Gap(code, location, message);
        }
    }

    // Information, not a failure: the views a reader can choose were all tried.
    internal void MixturesNotTried(string location)
    {
        if (_mixtures.Add(location))
        {
            Gap("redaction.mixtures-not-tried", location, "A pattern was matched with tracked changes all accepted, all rejected and all shown, hidden text in and out and each alternate branch, but not with every mixture of these; literal text is matched in every mixture.");
        }
    }

    // Information: a plain-text search took text that is not written as the search text is.
    internal void Variant(string location, int matchIndex, string difference)
    {
        if (_variants.Add((location, matchIndex, difference)))
        {
            Gap("redaction.typographic-variant", location, $"Match {matchIndex}: {difference}.");
        }
    }

    internal void Survivor(string location, int matchIndex) => _survivors.Add(new RedactionSurvivor(location, matchIndex));
}
