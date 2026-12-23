using System.Globalization;
using System.Linq;
using System.Numerics;
using System.Text;
using System.Text.RegularExpressions;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// The verification's own reading of paragraphs, deliberately separate from the redaction's so that a fault in one does not hide in the other.
// The first walk carries every way the text read so far can have been read: an element a reader may not see leaves both the state from before
// it and the state after it. Literals are followed as partial matches, which covers every mixture. Patterns (and literals that a mark contains)
// need the strings themselves: every mixture while there are few, and always one walk for each view a reader can choose.
internal sealed partial class ReadingCheck
{
    private const int MaxTexts = 4096;
    private const long MaxTextCharacters = 1 << 26;
    private const int MaxChoices = 12;
    private const int MaxNamespaces = 6;

    private readonly RedactionContext _ctx;
    private readonly Func<string, int> _search;
    private readonly List<(int Index, string Text, bool IgnoreCase)> _literals = [];
    private readonly bool _keepTexts;
    private readonly HashSet<string> _hiding = new(StringComparer.Ordinal);
    private readonly List<(string Id, string Parent)> _bases = [];
    private bool _allHidden;
    private long _spent;

    // What the part being read offers, noted by the first walk.
    private long _said;
    private bool _revisions, _hidden, _differs, _other, _codes, _caps, _capsNowDiffers, _capsBeforeDiffers, _labelled, _ruby, _branches;
    private readonly Dictionary<string, int> _names = new(StringComparer.Ordinal);
    private ulong _namespaces;
    private readonly Dictionary<string, (bool? Hidden, bool? Caps, string Base)> _own = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _defaults = new(StringComparer.Ordinal);
    private bool _hiddenByDefault, _capitalsByDefault;
    private Func<MarkupNode, string?>? _labels;
    private readonly HashSet<string> _capitals = new(StringComparer.Ordinal);
    private bool _allCapitals;
    private string _location = "/";

    // search returns the index of the first match found in a string outside every mark, or -1.
    public ReadingCheck(RedactionContext ctx, Func<string, int> search)
    {
        _ctx = ctx;
        _search = search;
        for (int i = 0; i < ctx.Plan.Matches.Count; i++)
        {
            RedactionMatch m = ctx.Plan.Matches[i];
            StringComparison comparison = m.IgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            if (m.IsRegex || ctx.Marks.Any(mark => mark.Contains(m.PatternText, comparison)))
            {
                _keepTexts = true;
            }
            else
            {
                _literals.Add((i, m.CanonicalText, m.IgnoreCase));
            }
        }
    }

    // A drawing anywhere in the package sets capitals, which shapes inherit through layouts and masters.
    public bool DrawingCapitals { get; set; }

    // Reads a w:styles part for the styles that hide text or show it in capitals.
    public void AddStyles(MarkupNode styles)
    {
        var capitals = new HashSet<string>(StringComparer.Ordinal);
        var defaults = new List<string>();
        foreach (MarkupNode s in Elements(styles))
        {
            bool hides = Elements(s).Any(Vanishes);
            bool caps = Elements(s).Any(Capital);
            if (s.LocalNameString == "docDefaults")
            {
                _allHidden |= hides;
                _allCapitals |= caps;
                _hiddenByDefault |= hides;
                _capitalsByDefault |= caps;
            }
            else if (s.LocalNameString == "style" && RedactionSupport.Attr(s, "styleId") is { } id)
            {
                foreach (MarkupNode b in Elements(s).Where(static e => e.LocalNameString == "basedOn"))
                {
                    _bases.Add((id, RedactionSupport.Attr(b, "val") ?? string.Empty));
                }

                MarkupNode run = Elements(s).FirstOrDefault(static e => e.LocalNameString == "rPr");
                string based = Elements(s).Where(static e => e.LocalNameString == "basedOn").Select(static e => RedactionSupport.Attr(e, "val")).FirstOrDefault() ?? string.Empty;
                _own[id] = (SetsHidden(run), Sets(run, "caps", "smallCaps"), based);
                if (RedactionSupport.Attr(s, "default") is "1" or "true" or "on")
                {
                    defaults.Add(id);
                    _defaults[RedactionSupport.Attr(s, "type") ?? "paragraph"] = id;
                }

                if (hides)
                {
                    _hiding.Add(id);
                }

                if (caps)
                {
                    capitals.Add(id);
                }
            }
        }

        Inherit(_hiding);
        Inherit(capitals);
        _capitals.UnionWith(capitals);
        _allHidden |= defaults.Exists(_hiding.Contains);
        _allCapitals |= defaults.Exists(_capitals.Contains);
    }

    private void Inherit(HashSet<string> ids)
    {
        var children = _bases.ToLookup(static b => b.Parent, static b => b.Id, StringComparer.Ordinal);
        var pending = new Stack<string>(ids);
        while (pending.TryPop(out string? parent))
        {
            foreach (string child in children[parent])
            {
                if (ids.Add(child))
                {
                    pending.Push(child);
                }
            }
        }
    }

    private static bool Capital(MarkupNode el)
    {
        Nesting.Check();
        return (el.LocalNameString is "caps" or "smallCaps" && RedactionSupport.Attr(el, "val") is not ("0" or "false" or "off")) || Elements(el).Any(Capital);
    }

    // What a set of properties switches itself: on, off or nothing.
    private static bool? Sets(MarkupNode properties, params string[] names)
    {
        MarkupNode[] set = properties.IsNull ? [] : [.. Elements(properties).Where(e => names.Contains(e.LocalNameString))];
        return set.Length == 0 ? null : set.Any(static e => RedactionSupport.Attr(e, "val") is not ("0" or "false" or "off"));
    }

    private static bool? SetsHidden(MarkupNode properties) =>
        Sets(properties, "vanish", "specVanish") is { } vanish ? vanish || Sets(properties, "webHidden") == true : Sets(properties, "webHidden");

    private static MarkupNode Child(MarkupNode el, string name) => el.IsNull ? default : Elements(el).FirstOrDefault(e => e.LocalNameString == name);

    private static string? Named(MarkupNode properties, string reference) =>
        Child(properties, reference) is { IsNull: false } named ? RedactionSupport.Attr(named, "val") : null;

    // ECMA-376 Part 1 §17.7.3: direct formatting decides; otherwise each level of style that sets a toggle switches it, over the defaults.
    private bool Effective(bool capitals, MarkupNode properties, Where at, string? paragraph)
    {
        if ((capitals ? Sets(properties, "caps", "smallCaps") : SetsHidden(properties)) is { } direct)
        {
            return direct;
        }

        bool? result = null;
        foreach (string? level in (string?[])[at.TableStyle ?? _defaults.GetValueOrDefault("table"), paragraph ?? _defaults.GetValueOrDefault("paragraph"), Named(properties, "rStyle") ?? _defaults.GetValueOrDefault("character")])
        {
            string? id = level;
            for (int depth = 0; depth < 32 && id is not null && _own.TryGetValue(id, out var style); depth++, id = style.Base)
            {
                if ((capitals ? style.Caps : style.Hidden) is { } set)
                {
                    result = (result ?? false) ^ set;
                    break;
                }
            }
        }

        return result ?? (capitals ? _capitalsByDefault : _hiddenByDefault);
    }

    // A run's formatting as it is now and as it was before a tracked change.
    private static (MarkupNode Now, MarkupNode Before) Formats(MarkupNode run)
    {
        MarkupNode now = Child(run, "rPr");
        MarkupNode change = Child(now, "rPrChange");
        return (now, change.IsNull ? now : Child(change, "rPr"));
    }

    // Which of now (1), before (2) and any formatting (4) show a run in capitals.
    private int CapitalsOf(MarkupNode run, Where at)
    {
        (MarkupNode now, MarkupNode before) = Formats(run);
        int shown = (Effective(true, now, at, at.Style) ? 1 : 0) | (Effective(true, before, at, at.EarlierStyle) ? 2 : 0);
        bool any = shown != 0 || _allCapitals || Elements(run).Any(e => e.LocalNameString == "rPr" && (Capital(e) || Refers(_capitals, Named(e, "rStyle"))))
            || Refers(_capitals, at.TableStyle) || Refers(_capitals, at.Style) || Refers(_capitals, at.EarlierStyle) || Refers(_capitals, Named(before, "rStyle"));
        return any ? shown | 4 : 0;
    }

    private static bool Refers(HashSet<string> styles, string? id) => id is not null && styles.Contains(id);

    // The indexes of the matches that some reading of this part still shows.
    public IEnumerable<int> Read(MarkupNode document, string location, Func<MarkupNode, string?>? labels = null)
    {
        _labels = labels;
        var hits = new SortedSet<int>();
        _location = location;
        _revisions = _hidden = _differs = _other = _codes = _caps = _capsNowDiffers = _capsBeforeDiffers = _labelled = _ruby = _branches = false;
        _names.Clear();
        _namespaces = 0;
        // As stored, and again as shown where formatting capitalises (which the first pass finds out).
        foreach (bool code in (ReadOnlySpan<bool>)[false, true])
        {
            var heard = new Heard();
            Walk(document, heard, new Where(code, 0, null), hits);
            End(heard, hits);
        }

        // 0: as stored. 1: capitals as formatted now. 2: as before the changes. 4: any formatting.
        int[] cases = !_caps ? [0] : [0, 4, .. _capsNowDiffers ? [1] : Array.Empty<int>(), .. _capsBeforeDiffers ? [2] : Array.Empty<int>()];
        foreach (int shown in cases.Skip(1))
        {
            foreach (bool code in (ReadOnlySpan<bool>)[false, true])
            {
                var heard = new Heard();
                Walk(document, heard, new Where(code, shown, null), hits);
                End(heard, hits);
            }
        }

        if (!_keepTexts)
        {
            return hits;
        }

        bool tooMany = _names.Count > 64 || BitOperations.PopCount(_namespaces) > MaxNamespaces;
        if (tooMany)
        {
            _ctx.Report.Unchecked("redaction.readings-unchecked", _location, "Alternate content needs more namespaces than every reader can be tried for.");
        }

        foreach (View view in Views(tooMany))
        {
            foreach (bool code in _codes ? new[] { false, true } : [false])
            {
                foreach (int shown in cases)
                {
                    var line = new Heard { Line = new StringBuilder() };
                    Walk(document, line, new Where(code, shown, view), hits);
                    End(line, hits);
                }
            }
        }

        return hits;
    }

    private IEnumerable<View> Views(bool tooMany)
    {
        bool[] no = [false];
        bool[] either = [false, true];

        // One reader understands a namespace everywhere or nowhere.
        var readers = new List<ulong?> { null };
        if (_branches && tooMany)
        {
            readers.Add(0);
            readers.Add(_namespaces);
        }
        else if (_branches)
        {
            for (ulong set = _namespaces; ; set = (set - 1) & _namespaces)
            {
                readers.Add(set);
                if (set == 0)
                {
                    break;
                }
            }
        }

        int[] hiddenViews = !_hidden ? [0] : _differs ? [0, 1, 2] : [0, 1];
        foreach ((bool accepted, bool rejected) in _revisions ? [(true, false), (false, true), (false, false)] : new[] { (false, false) })
        {
            foreach (bool joined in _revisions || _hidden ? (accepted || rejected ? no : either) : no)
            {
                foreach (int plain in hiddenViews)
                {
                    foreach (bool bare in _other ? either : no)
                    {
                        foreach (bool unlabelled in _labelled ? either : no)
                        {
                            foreach (int ruby in _ruby ? new[] { -1, 0, 1 } : [-1])
                            {
                                foreach (ulong? reader in readers)
                                {
                                    yield return new View(accepted, rejected, joined, plain, bare, unlabelled, reader, ruby);
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    // One way a reader can choose to look: changes accepted or rejected (neither: both texts shown), every optional paragraph mark left out,
    // hidden text shown (0), left out as the state formats it (1) or wherever anything may hide it (2), unknown extensions and labels left
    // out, the namespaces the reader understands (null: every branch is read) and one side of ruby (-1: both).
    private sealed record View(bool Accepted, bool Rejected, bool Joined, int Hidden, bool NoExtensions, bool NoLabels, ulong? Understood, int Ruby);

    // Shown: which capitals are applied to the text.
    private readonly record struct Where(bool Code, int Shown, View? View)
    {
        public bool InParagraph { get; init; }

        public bool Markup { get; init; }

        public bool ParagraphHidden { get; init; }

        public bool TableHidden { get; init; }

        public bool InDeletion { get; init; }

        public int Caps { get; init; }

        public string? Style { get; init; }

        public string? EarlierStyle { get; init; }

        public string? TableStyle { get; init; }
    }

    private sealed class Piece(Piece? before, string text)
    {
        public Piece? Before { get; } = before;

        public string Text { get; } = text;

        public long Length { get; } = (before?.Length ?? 0) + text.Length;
    }

    private sealed class Heard
    {
        public HashSet<(int Literal, int Length)> Partial = [];

        public HashSet<Piece?> Texts = [null];

        // How many stretches since the last break some readers see and others do not.
        public int Choices;

        // Too many to try every mixture; the views still cover what a reader can choose.
        public bool Abandoned;

        // Set when one view is read: the line as that view shows it.
        public StringBuilder? Line;

        public void Add(Heard other)
        {
            Partial.UnionWith(other.Partial);
            Texts.UnionWith(other.Texts);
            Choices = Math.Max(Choices, other.Choices);
            Abandoned |= other.Abandoned;
        }
    }

    private static Heard Copy(Heard heard) => new() { Partial = [.. heard.Partial], Texts = [.. heard.Texts], Choices = heard.Choices, Abandoned = heard.Abandoned };

    private void Walk(MarkupNode parent, Heard heard, Where at, SortedSet<int> hits)
    {
        Nesting.Check();
        int sibling = 0;
        List<ulong> prior = [];
        for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            if (c.Kind != MarkupNodeKind.Element)
            {
                if (at.Markup && !at.Code && c.Kind == MarkupNodeKind.Text && !(string.IsNullOrWhiteSpace(c.InnerText) && c.InnerText.Contains('\n')))
                {
                    Say(heard, Cased(c.InnerText, at), hits);
                }

                continue;
            }

            NsKind ns = Ns.Classify(c.NamespaceUriBytes);
            string name = c.LocalNameString;
            var choice = new Choice(0, [], 0);
            if (ns == NsKind.Mc && name is "Choice" or "Fallback")
            {
                choice = new Choice(name == "Choice" ? Requires(c) : 0, [.. prior], 0);
                if (name == "Choice")
                {
                    prior.Add(choice.Requires);
                }
            }
            else if (ns == NsKind.Wml && name is "rt" or "rubyBase")
            {
                choice = new Choice(0, [], sibling++);
            }

            bool optional = MayBeMissing(c, ns, name, at);
            if (optional && at.View is { } view && Drops(view, c, ns, name, at, choice))
            {
                continue;
            }

            if (ns == NsKind.Wml && name is "body" or "tc" or "txbxContent" or "comment" or "footnote" or "endnote" or "hdr" or "ftr" or "docPartBody")
            {
                var story = new Heard { Line = at.View is null ? null : new StringBuilder() };
                Walk(c, story, at with { InParagraph = false, Markup = false, ParagraphHidden = false, Style = null, EarlierStyle = null, Caps = 0 }, hits);
                End(story, hits);
                continue;
            }

            bool markup = (name == "textbox" && c.NamespaceUri == "urn:schemas-microsoft-com:vml" && Elements(c).All(static e => e.LocalNameString != "txbxContent"))
                || (name == "text" && c.NamespaceUri == "http://www.w3.org/2000/svg");
            Heard? before = optional && at.View is null ? Copy(heard) : null;
            long said = _said;
            if (markup || (name == "p" && ns is NsKind.Wml or NsKind.Dml) || (ns == NsKind.Sml && name is "si" or "is" or "text" or "rPh"))
            {
                Paragraph(c, ns, heard, at, markup, hits);
            }
            else
            {
                Content(c, ns, name, heard, at, hits);
            }

            if (before is not null && _said != said)
            {
                Note(c, ns, name, at, choice);
                heard.Add(before);
                heard.Choices++;
            }
        }
    }

    private void Paragraph(MarkupNode c, NsKind ns, Heard heard, Where at, bool markup, SortedSet<int> hits)
    {
        bool wordHidden = ns == NsKind.Wml && (_allHidden || at.TableHidden || Elements(c).Any(e => e.LocalNameString == "pPr" && Refers(e, "pStyle")));
        MarkupNode properties = ns == NsKind.Wml ? Child(c, "pPr") : default;
        MarkupNode change = Child(properties, "pPrChange");
        int caps = markup && StyledCase(c) ? 7 : 0;
        _caps |= caps != 0;
        Where inside = at with
        {
            InParagraph = true,
            Markup = markup,
            ParagraphHidden = wordHidden,
            Caps = caps,
            Style = Named(properties, "pStyle"),
            EarlierStyle = Named(change.IsNull ? properties : Child(change, "pPr"), "pStyle"),
        };
        Heard into = at.InParagraph ? new Heard { Line = at.View is null ? null : new StringBuilder() } : heard;
        if (ns is NsKind.Wml or NsKind.Dml && _labels?.Invoke(c) is { Length: > 0 } label)
        {
            Label(into, label, at, hits);
        }

        Walk(c, into, inside, hits);
        if (at.InParagraph || ns != NsKind.Wml)
        {
            End(into, hits);
            return;
        }

        (bool deleted, bool inserted, bool hidden) = Mark(c);
        bool now = Effective(false, Child(properties, "rPr"), inside, inside.Style);
        bool before = Effective(false, Child(properties, "rPr"), inside, inside.EarlierStyle);
        hidden |= wordHidden || now || before;
        bool optional = deleted || inserted || hidden;
        if (at.View is { } view)
        {
            bool gone = (view.Joined && optional) || (view.Accepted && deleted) || (view.Rejected && inserted)
                || (view.Hidden == 2 && hidden) || (view.Hidden == 1 && (view.Rejected ? before : now));
            if (!gone)
            {
                End(into, hits);
            }
        }
        else if (optional)
        {
            _revisions |= deleted || inserted;
            _hidden |= hidden;
            _differs |= hidden && !(now && before);

            // Read on into the next paragraph, or stop here.
            into.Choices++;
            Heard ended = Copy(into);
            End(ended, hits);
            into.Add(ended);
        }
        else
        {
            End(into, hits);
        }
    }

    // A list label, read with and without the paragraph it numbers.
    private void Label(Heard into, string label, Where at, SortedSet<int> hits)
    {
        label = at.Shown == 4 ? label.ToUpperInvariant() : label;
        _caps |= label.Any(char.IsLower);
        if (at.View is { } view)
        {
            if (!view.NoLabels)
            {
                Say(into, label, hits);
            }

            return;
        }

        _labelled = true;
        Heard without = Copy(into);
        Say(into, label, hits);
        into.Add(without);
        into.Choices++;
    }

    private static string Cased(string text, Where at) => (at.Shown & at.Caps) != 0 ? text.ToUpperInvariant() : text;

    private void Characters(MarkupNode properties, string name, string standard, Heard heard, Where at, SortedSet<int> hits)
    {
        MarkupNode element = properties.IsNull ? default : Elements(properties).FirstOrDefault(e => e.LocalNameString == name);
        if (!at.Code)
        {
            Say(heard, element.IsNull ? standard : RedactionSupport.Attr(element, "val") ?? string.Empty, hits);
        }
    }

    // ECMA-376 Part 1 §22.1: delimiters, n-ary operators, accents and group characters are written in attributes.
    private bool MathObject(MarkupNode c, string name, Heard heard, Where at, SortedSet<int> hits)
    {
        MarkupNode properties = Elements(c).FirstOrDefault(e => e.LocalNameString == name + "Pr");
        switch (name)
        {
            case "d":
                Characters(properties, "begChr", "(", heard, at, hits);
                int count = 0;
                foreach (MarkupNode e in Elements(c).Where(static e => e.LocalNameString == "e"))
                {
                    if (count++ > 0)
                    {
                        Characters(properties, "sepChr", "|", heard, at, hits);
                    }

                    Walk(e, heard, at, hits);
                }

                Characters(properties, "endChr", ")", heard, at, hits);
                return true;
            case "nary":
                Characters(properties, "chr", "\u222B", heard, at, hits);
                Walk(c, heard, at, hits);
                return true;
            case "acc" or "groupChr":
                Walk(c, heard, at, hits);
                Characters(properties, "chr", name == "acc" ? "\u0302" : "\u23DF", heard, at, hits);
                return true;
            default:
                return false;
        }
    }

    private void Content(MarkupNode c, NsKind ns, string name, Heard heard, Where at, SortedSet<int> hits)
    {
        bool word = ns is NsKind.Wml;
        int caps = 0;
        if (ns == NsKind.Dml && name is "r" or "fld")
        {
            string? cap = Child(c, "rPr") is { IsNull: false } own ? RedactionSupport.Attr(own, "cap") : null;
            caps = cap is "all" or "small" ? 7 : cap is null && DrawingCapitals ? 4 : 0;
        }
        else if (ns is NsKind.Wml or NsKind.Math && name == "r")
        {
            caps = CapitalsOf(c, at);
        }
        else if (at.Markup && StyledCase(c))
        {
            caps = 7;
        }

        if (caps != 0)
        {
            _caps = true;
            _capsNowDiffers |= (caps & 1) == 0;
            _capsBeforeDiffers |= ((caps >> 1) & 1) != (caps & 1);
            at = at with { Caps = at.Caps | caps };
        }

        if (at.Markup && !at.Code && name == "br")
        {
            Say(heard, "\n", hits);
        }
        else if (at.InParagraph && !at.Markup && ((word && name == "sym") || name == "symEx"))
        {
            string? shown = ShownForms.Symbol(c);
            if (shown is null && _ctx.Plan.Matches.Count > 0)
            {
                _ctx.Report.Unchecked("redaction.unchecked", _location, "A symbol of a font whose characters are not known; it may spell part of a match.");
            }

            if (!at.Code)
            {
                Say(heard, Cased(shown ?? "\uFFFD", at), hits);
            }
        }
        else if (at.InParagraph && ns == NsKind.Math && MathObject(c, name, heard, at, hits))
        {
        }
        else if (at.InParagraph && !at.Markup && name == "t" && ns is NsKind.Wml or NsKind.Dml or NsKind.Math or NsKind.Sml)
        {
            if (!at.Code)
            {
                Say(heard, Cased(ns == NsKind.Sml ? EncodedText.DecodeX(c.InnerText) : ns is NsKind.Dml or NsKind.Wml ? ShownForms.DrawingText(c, c.InnerText) ?? c.InnerText : c.InnerText, at), hits);
            }
        }
        else if (at.InParagraph && word && name == "delText")
        {
            if (!at.Code)
            {
                Say(heard, Cased(c.InnerText, at), hits);
            }
        }
        else if (at.InParagraph && word && name is "instrText" or "delInstrText")
        {
            _codes = true;
            if (at.Code)
            {
                Say(heard, c.InnerText, hits);
            }
            else if (FieldText.Displayed(c.InnerText) is { } display)
            {
                Say(heard, Cased(c.InnerText[display..], at), hits);
            }
        }
        else if (at.InParagraph && !at.Code && ((word && name is "tab" or "ptab" or "br" or "cr" or "noBreakHyphen") || (ns == NsKind.Dml && name == "br")))
        {
            Say(heard, name switch { "tab" or "ptab" => "\t", "noBreakHyphen" => "-", _ => "\n" }, hits);
        }
        else
        {
            bool table = word && name == "tbl" && Elements(c).Any(e => e.LocalNameString == "tblPr" && Refers(e, "tblStyle"));
            if (word && name == "tbl")
            {
                at = at with { TableStyle = Named(Child(c, "tblPr"), "tblStyle") };
            }

            bool deletion = word && name is "del" or "moveFrom";
            Walk(c, heard, at with { TableHidden = at.TableHidden || table, InDeletion = at.InDeletion || deletion }, hits);
        }
    }

    // An mc:Choice or Fallback (the namespaces it requires and those of the choices before it, as bits), or one side of ruby.
    private readonly record struct Choice(ulong Requires, ulong[] Prior, int Side);

    private ulong Requires(MarkupNode choice)
    {
        ulong bits = 0;
        foreach (string prefix in (choice.GetAttribute("Requires") ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
        {
            string name = choice.TryResolvePrefix(prefix, out string uri) ? uri : prefix;
            if (!_names.TryGetValue(name, out int index))
            {
                _names[name] = index = _names.Count;
            }

            bits |= 1UL << (index & 63);
        }

        return bits;
    }

    private bool MayBeMissing(MarkupNode el, NsKind ns, string name, Where at) => ns switch
    {
        NsKind.Wml when name is "delText" or "delInstrText" => !at.InDeletion,
        NsKind.Wml when name is "del" or "ins" or "moveFrom" or "moveTo" or "rt" or "rubyBase" => true,
        NsKind.Wml or NsKind.Math when name == "r" => _allHidden || at.ParagraphHidden || at.TableHidden
            || Effective(false, Formats(el).Now, at, at.Style) || Effective(false, Formats(el).Before, at, at.EarlierStyle)
            || Elements(el).Any(e => e.LocalNameString == "rPr" && Ns.Classify(e.NamespaceUriBytes) == NsKind.Wml && (Vanishes(e) || Refers(e, "rStyle"))),
        NsKind.Mc => name is "Choice" or "Fallback",
        NsKind.Other when at.Markup => MayHide(el),
        NsKind.Other => at.InParagraph,
        _ => false,
    };

    // Whether a view leaves out an element that only some readers see.
    private bool Drops(View view, MarkupNode el, NsKind ns, string name, Where at, Choice choice)
    {
        if (ns == NsKind.Mc)
        {
            return view.Understood is { } understood && !((choice.Requires & ~understood) == 0 && Array.TrueForAll(choice.Prior, p => (p & ~understood) != 0));
        }

        return ns switch
        {
            NsKind.Wml when name is "rt" or "rubyBase" => view.Ruby >= 0 && view.Ruby != choice.Side,
            NsKind.Wml when name is "del" or "moveFrom" or "delText" or "delInstrText" => view.Accepted,
            NsKind.Wml when name is "ins" or "moveTo" => view.Rejected,
            NsKind.Wml or NsKind.Math when name == "r" => view.Hidden == 2
                || (view.Hidden == 1 && Effective(false, view.Rejected ? Formats(el).Before : Formats(el).Now, at, view.Rejected ? at.EarlierStyle : at.Style)),
            NsKind.Other when MayHide(el) => view.Hidden != 0,
            _ => view.NoExtensions,
        };
    }

    // Style sheets are not resolved, so a class or a style property that could hide counts as hiding.
    private static bool MayHide(MarkupNode el) =>
        el.GetAttribute("display") == "none" || el.GetAttribute("visibility") is "hidden" or "collapse" || el.GetAttribute("class") is not null
        || el.GetAttribute("opacity") == "0" || el.GetAttribute("fill-opacity") == "0" || el.GetAttribute("fill") == "none" || el.GetAttribute("font-size") == "0"
        || (el.GetAttribute("style") is { } style && ((string[])["display", "visibility", "opacity", "fill", "font-size"]).Any(p => style.Contains(p, StringComparison.OrdinalIgnoreCase)));

    private static bool StyledCase(MarkupNode el) =>
        el.GetAttribute("class") is not null || el.GetAttribute("style") is { } style
            && (style.Contains("text-transform", StringComparison.OrdinalIgnoreCase) || style.Contains("font-variant", StringComparison.OrdinalIgnoreCase));

    private void Note(MarkupNode el, NsKind ns, string name, Where at, Choice choice)
    {
        if (ns == NsKind.Mc)
        {
            _branches = true;
            _namespaces |= choice.Requires;
            foreach (ulong p in choice.Prior)
            {
                _namespaces |= p;
            }
        }
        else if (ns == NsKind.Wml && name is "rt" or "rubyBase")
        {
            _ruby = true;
        }
        else if (ns == NsKind.Wml && name is "del" or "moveFrom" or "delText" or "delInstrText" or "ins" or "moveTo")
        {
            _revisions = true;
        }
        else if (ns == NsKind.Other && !at.Markup)
        {
            _other = true;
        }
        else
        {
            _hidden = true;
            _differs |= ns is not (NsKind.Wml or NsKind.Math)
                || !(Effective(false, Formats(el).Now, at, at.Style) && Effective(false, Formats(el).Before, at, at.EarlierStyle));
        }
    }

    // Where the tracked paragraph mark of a paragraph stands: deleted, inserted, hidden.
    private (bool Deleted, bool Inserted, bool Hidden) Mark(MarkupNode paragraph)
    {
        bool deleted = false, inserted = false, hidden = false;
        foreach (MarkupNode rPr in Elements(paragraph).Where(static e => e.LocalNameString == "pPr").SelectMany(Elements).Where(static e => e.LocalNameString == "rPr"))
        {
            hidden |= Vanishes(rPr) || Refers(rPr, "rStyle");
            deleted |= Elements(rPr).Any(static e => e.LocalNameString is "del" or "moveFrom");
            inserted |= Elements(rPr).Any(static e => e.LocalNameString is "ins" or "moveTo");
        }

        return (deleted, inserted, hidden);
    }

    private static bool Vanishes(MarkupNode el)
    {
        Nesting.Check();
        return (el.LocalNameString is "vanish" or "specVanish" or "webHidden" && RedactionSupport.Attr(el, "val") is not ("0" or "false" or "off"))
            || Elements(el).Any(Vanishes);
    }

    private bool Refers(MarkupNode el, string reference)
    {
        Nesting.Check();
        return _hiding.Count > 0 && Elements(el).Any(e => (e.LocalNameString == reference && _hiding.Contains(RedactionSupport.Attr(e, "val") ?? string.Empty)) || Refers(e, reference));
    }

    private static IEnumerable<MarkupNode> Elements(MarkupNode parent)
    {
        for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            if (c.Kind == MarkupNodeKind.Element)
            {
                yield return c;
            }
        }
    }

    private void Say(Heard heard, string text, SortedSet<int> hits)
    {
        if (text.Length == 0)
        {
            return;
        }

        _said++;
        if (heard.Line is { } line)
        {
            line.Append(text);
            return;
        }

        if (_literals.Count > 0)
        {
            var next = new HashSet<(int Literal, int Length)>();
            foreach (char c in text)
            {
                next.Clear();
                for (int i = 0; i < _literals.Count; i++)
                {
                    Follow(i, 0, c, next, hits);
                }

                foreach ((int literal, int length) in heard.Partial)
                {
                    Follow(literal, length, c, next, hits);
                }

                (heard.Partial, next) = (next, heard.Partial);
            }
        }

        if (!_keepTexts || heard.Abandoned)
        {
            return;
        }

        if (heard.Choices > MaxChoices || heard.Texts.Count > MaxTexts)
        {
            NotEveryMixture();
            heard.Abandoned = true;
            heard.Texts = [null];
            return;
        }

        var longer = new HashSet<Piece?>(heard.Texts.Count);
        foreach (Piece? before in heard.Texts)
        {
            longer.Add(new Piece(before, text));
        }

        heard.Texts = longer;
    }

    // A literal that a mark contains is searched in the strings like a pattern, but has to be found in every mixture.
    private void NotEveryMixture()
    {
        if (_ctx.Plan.Matches.Any(static m => m.IsRegex))
        {
            _ctx.Report.MixturesNotTried(_location);
        }

        if (_literals.Count < _ctx.Plan.Matches.Count(static m => !m.IsRegex))
        {
            TooMany();
        }
    }

    private void Follow(int literal, int length, char c, HashSet<(int, int)> next, SortedSet<int> hits)
    {
        (int index, string text, bool ignoreCase) = _literals[literal];
        char wanted = text[length];
        if (text[0] != Typography.SoftHyphen)
        {
            // A soft hyphen is passed over, and what stands for another character is read as that one.
            if (c == Typography.SoftHyphen)
            {
                if (length > 0)
                {
                    next.Add((literal, length));
                }

                return;
            }

            c = Typography.Fold(c);
        }

        if (wanted == c || (ignoreCase && char.ToUpperInvariant(wanted) == char.ToUpperInvariant(c)))
        {
            if (length + 1 == text.Length)
            {
                hits.Add(index);
            }
            else
            {
                next.Add((literal, length + 1));
            }
        }
    }

    // A paragraph ends: what was read is searched, and nothing carries over.
    private void End(Heard heard, SortedSet<int> hits)
    {
        if (heard.Line is { } line)
        {
            if (line.Length > 0 && _search(line.ToString()) is var found and >= 0)
            {
                hits.Add(found);
            }

            line.Clear();
            return;
        }

        // Without a choice there is only the one reading, which the views search.
        if (_keepTexts && heard.Choices > 0 && !heard.Abandoned)
        {
            long characters = heard.Texts.Sum(static p => (p?.Length ?? 0) + 1);
            if (_spent + characters > MaxTextCharacters)
            {
                NotEveryMixture();
            }
            else
            {
                _spent += characters;
                var seen = new HashSet<string>(StringComparer.Ordinal);
                var parts = new Stack<string>();
                foreach (Piece? last in heard.Texts)
                {
                    parts.Clear();
                    for (Piece? p = last; p is not null; p = p.Before)
                    {
                        parts.Push(p.Text);
                    }

                    string value = string.Concat(parts);
                    if (seen.Add(value) && _search(value) is var hit and >= 0)
                    {
                        hits.Add(hit);
                    }
                }
            }
        }

        heard.Partial.Clear();
        heard.Texts = [null];
        heard.Choices = 0;
        heard.Abandoned = false;
    }

    private void TooMany() =>
        _ctx.Report.Unchecked("redaction.readings-unchecked", _location, "Tracked changes, hidden or alternate text give a paragraph more readings than the verification can try.");

    // ECMA-376 Part 1 §18.3.1.46: codes that begin with & change the font or move to another section of a header or footer; the text reads on across them.
    public static bool IsHeaderOrFooter(MarkupNode element) =>
        element.LocalNameString is "oddHeader" or "oddFooter" or "evenHeader" or "evenFooter" or "firstHeader" or "firstFooter";

    public static string WithoutCodes(string header) => HeaderCode().Replace(header, static m => m.Groups[1].Value switch
    {
        "&" => "&",
        "L" or "C" or "R" => "\n",
        _ => string.Empty,
    });

    [GeneratedRegex("&(&|\"[^\"]*\"|K.{6}|[0-9]+|.)", RegexOptions.CultureInvariant | RegexOptions.Singleline)]
    private static partial Regex HeaderCode();
}
