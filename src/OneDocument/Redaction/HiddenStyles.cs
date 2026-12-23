using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Redaction;

// How formatting may show a run: in capitals by some formatting, as formatted now, and as formatted before the tracked changes.
[Flags]
internal enum Capitals : byte
{
    None = 0,
    Maybe = 1,
    Now = 2,
    Before = 4,
}

// The styles that hide text (w:vanish, w:specVanish or w:webHidden) or show it in capitals. Any reference to one is treated as text a reader
// may not see; what a reader of one state does see is worked out too, with direct formatting over styles.
internal sealed class HiddenStyles
{
    private readonly HashSet<string> _ids = new(StringComparer.Ordinal);
    private readonly Dictionary<string, List<string>> _basedOn = new(StringComparer.Ordinal);

    private readonly HashSet<string> _capitals = new(StringComparer.Ordinal);
    private readonly Dictionary<string, (bool? Hidden, bool? Caps, string? BasedOn)> _styles = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _defaultStyle = new(StringComparer.Ordinal);
    private bool _allCapitals, _hiddenByDefault, _capitalsByDefault;

    // Document defaults or a default style hide: every run may be hidden.
    public bool Everything { get; private set; }

    // A drawing anywhere in the package sets capitals, which shapes inherit through layouts and masters.
    public bool DrawingCapitals { get; set; }

    public void Add(MarkupNode styles)
    {
        var found = new List<string>();
        var capitals = new List<string>();
        var defaults = new List<string>();
        for (MarkupNode s = styles.FirstChild; !s.IsNull; s = s.NextSibling)
        {
            if (s.Kind != MarkupNodeKind.Element)
            {
                continue;
            }

            if (s.LocalName.SequenceEqual("docDefaults"u8))
            {
                Everything |= HasVanish(s);
                _allCapitals |= Has(s, "caps"u8, "smallCaps"u8);
                _hiddenByDefault |= HasVanish(s);
                _capitalsByDefault |= Has(s, "caps"u8, "smallCaps"u8);
                continue;
            }

            if (!s.LocalName.SequenceEqual("style"u8) || RedactionSupport.Attr(s, "styleId") is not { } id)
            {
                continue;
            }

            for (MarkupNode c = s.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element && c.LocalName.SequenceEqual("basedOn"u8) && RedactionSupport.Attr(c, "val") is { } parent)
                {
                    if (!_basedOn.TryGetValue(parent, out List<string>? children))
                    {
                        _basedOn[parent] = children = [];
                    }

                    children.Add(id);
                }
            }

            MarkupNode run = Child(s, "rPr"u8);
            MarkupNode basedOn = Child(s, "basedOn"u8);
            _styles[id] = (OwnHidden(run), Own(run, "caps"u8, "smallCaps"u8), basedOn.IsNull ? null : RedactionSupport.Attr(basedOn, "val"));
            if (RedactionSupport.Attr(s, "default") is "1" or "true" or "on")
            {
                defaults.Add(id);
                _defaultStyle[RedactionSupport.Attr(s, "type") ?? "paragraph"] = id;
            }

            if (HasVanish(s))
            {
                found.Add(id);
            }

            if (Has(s, "caps"u8, "smallCaps"u8))
            {
                capitals.Add(id);
            }
        }

        foreach (string id in found)
        {
            _ids.Add(id);
        }

        Inherit(_ids);
        foreach (string id in capitals)
        {
            _capitals.Add(id);
        }

        Inherit(_capitals);

        // A default style applies where none is named, also when the property comes to it through basedOn.
        Everything |= defaults.Exists(_ids.Contains);
        _allCapitals |= defaults.Exists(_capitals.Contains);
    }

    private void Inherit(HashSet<string> ids)
    {
        var queue = new Queue<string>(ids);
        while (queue.Count > 0)
        {
            if (_basedOn.TryGetValue(queue.Dequeue(), out List<string>? children))
            {
                foreach (string child in children)
                {
                    if (ids.Add(child))
                    {
                        queue.Enqueue(child);
                    }
                }
            }
        }
    }

    // The style a paragraph names now, or named before a tracked change of its properties.
    public static string? ParagraphStyle(MarkupNode paragraph, bool earlier)
    {
        MarkupNode properties = Child(paragraph, "pPr"u8);
        if (earlier && !properties.IsNull && Child(properties, "pPrChange"u8) is { IsNull: false } change)
        {
            properties = Child(change, "pPr"u8);
        }

        return StyleNamed(properties, "pStyle"u8);
    }

    public static string? TableStyle(MarkupNode table) => StyleNamed(Child(table, "tblPr"u8), "tblStyle"u8);

    // Whether a run (or, given its w:pPr, a paragraph mark) is hidden now, and before its tracked changes.
    public (bool Now, bool Before) RunHidden(MarkupNode run, string? table, string? paragraph, string? earlierParagraph)
    {
        (MarkupNode now, MarkupNode before) = Properties(run);
        return (Effective(false, OwnHidden(now), table, paragraph, StyleNamed(now, "rStyle"u8)),
            Effective(false, OwnHidden(before), table, earlierParagraph, StyleNamed(before, "rStyle"u8)));
    }

    public Capitals RunCapitals(MarkupNode run, string? table, string? paragraph, string? earlierParagraph)
    {
        (MarkupNode now, MarkupNode before) = Properties(run);
        Capitals shown = (Effective(true, Own(now, "caps"u8, "smallCaps"u8), table, paragraph, StyleNamed(now, "rStyle"u8)) ? Capitals.Now : 0)
            | (Effective(true, Own(before, "caps"u8, "smallCaps"u8), table, earlierParagraph, StyleNamed(before, "rStyle"u8)) ? Capitals.Before : 0);

        // Parts of a table style and earlier formatting apply where it is not worked out here.
        bool maybe = shown != 0 || _allCapitals || Capitalising(table) || Capitalising(paragraph) || Capitalising(earlierParagraph)
            || Has(Child(run, "rPr"u8), "caps"u8, "smallCaps"u8) || Capitalising(StyleNamed(now, "rStyle"u8)) || Capitalising(StyleNamed(before, "rStyle"u8));
        return maybe ? shown | Capitals.Maybe : Capitals.None;
    }

    private bool Capitalising(string? style) => style is not null && _capitals.Contains(style);

    // A run's properties now and, where a change is tracked, the ones it had before.
    private static (MarkupNode Now, MarkupNode Before) Properties(MarkupNode run)
    {
        MarkupNode now = run.IsNull ? default : Child(run, "rPr"u8);
        MarkupNode change = now.IsNull ? default : Child(now, "rPrChange"u8);
        return (now, change.IsNull ? now : Child(change, "rPr"u8));
    }

    // ECMA-376 Part 1 §17.7.3: hidden and capitals are toggle properties. Direct formatting decides; otherwise the table, paragraph and
    // character styles that set it switch it in turn, and the document defaults apply where none does.
    private bool Effective(bool capitals, bool? direct, string? table, string? paragraph, string? character)
    {
        if (direct is { } set)
        {
            return set;
        }

        bool? tableSays = Resolve(capitals, table ?? _defaultStyle.GetValueOrDefault("table"));
        bool? paragraphSays = Resolve(capitals, paragraph ?? _defaultStyle.GetValueOrDefault("paragraph"));
        bool? characterSays = Resolve(capitals, character ?? _defaultStyle.GetValueOrDefault("character"));
        return tableSays is null && paragraphSays is null && characterSays is null
            ? capitals ? _capitalsByDefault : _hiddenByDefault
            : (tableSays ?? false) ^ (paragraphSays ?? false) ^ (characterSays ?? false);
    }

    private bool? Resolve(bool capitals, string? id)
    {
        for (int depth = 0; depth < 32 && id is not null && _styles.TryGetValue(id, out var style); depth++, id = style.BasedOn)
        {
            if ((capitals ? style.Caps : style.Hidden) is { } set)
            {
                return set;
            }
        }

        return null;
    }

    private static string? StyleNamed(MarkupNode properties, ReadOnlySpan<byte> reference) =>
        !properties.IsNull && Child(properties, reference) is { IsNull: false } named ? RedactionSupport.Attr(named, "val") : null;

    private static bool? OwnHidden(MarkupNode properties) =>
        Own(properties, "vanish"u8, "specVanish"u8) is { } vanish ? vanish || Own(properties, "webHidden"u8, "webHidden"u8) == true : Own(properties, "webHidden"u8, "webHidden"u8);

    // What the properties themselves set: true, false or nothing.
    private static bool? Own(MarkupNode properties, ReadOnlySpan<byte> first, ReadOnlySpan<byte> second)
    {
        bool? value = null;
        if (!properties.IsNull)
        {
            for (MarkupNode c = properties.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element && (c.LocalName.SequenceEqual(first) || c.LocalName.SequenceEqual(second)))
                {
                    value = value == true || RedactionSupport.Attr(c, "val") is not ("0" or "false" or "off");
                }
            }
        }

        return value;
    }

    private static MarkupNode Child(MarkupNode el, ReadOnlySpan<byte> local)
    {
        if (!el.IsNull)
        {
            for (MarkupNode c = el.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element && c.LocalName.SequenceEqual(local))
                {
                    return c;
                }
            }
        }

        return default;
    }

    // Does this property element (or a tracked earlier version inside it) hide text?
    public bool Hides(MarkupNode properties) => HasVanish(properties) || References(properties, "rStyle"u8);

    public bool References(MarkupNode properties, ReadOnlySpan<byte> reference)
    {
        Nesting.Check();
        if (_ids.Count == 0)
        {
            return false;
        }

        for (MarkupNode c = properties.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            if (c.Kind != MarkupNodeKind.Element)
            {
                continue;
            }

            if (c.LocalName.SequenceEqual(reference) && RedactionSupport.Attr(c, "val") is { } id && _ids.Contains(id))
            {
                return true;
            }

            if (References(c, reference))
            {
                return true;
            }
        }

        return false;
    }

    private static bool HasVanish(MarkupNode el) => Has(el, "vanish"u8, "specVanish"u8) || Has(el, "webHidden"u8, "webHidden"u8);

    // Is either property switched on anywhere inside?
    private static bool Has(MarkupNode el, ReadOnlySpan<byte> first, ReadOnlySpan<byte> second)
    {
        Nesting.Check();
        for (MarkupNode c = el.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            if (c.Kind != MarkupNodeKind.Element)
            {
                continue;
            }

            ReadOnlySpan<byte> n = c.LocalName;
            if ((n.SequenceEqual(first) || n.SequenceEqual(second)) && RedactionSupport.Attr(c, "val") is not ("0" or "false" or "off"))
            {
                return true;
            }

            if (Has(c, first, second))
            {
                return true;
            }
        }

        return false;
    }
}
