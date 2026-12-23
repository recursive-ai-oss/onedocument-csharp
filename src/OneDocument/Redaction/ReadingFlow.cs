using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// The text of a story (a body, a cell, a text box) as every reader may see it. Tracked insertions and deletions can each be accepted or
// rejected, hidden text can be shown or not, and alternate content gives one branch or another, so each such stretch is one that may be left
// out. A paragraph break whose mark is inserted, deleted or hidden may join the paragraph to the next.
internal sealed class ReadingFlow
{
    internal enum Alternative : byte
    {
        None,
        Deleted,
        Inserted,
        Hidden,
        Branch,
        Other,
        Label,
        Ruby,
    }

    internal enum ItemKind : byte
    {
        Text,
        Break, // a paragraph break every reader sees: no match crosses it
        Join, // a paragraph break some readers do not see
    }

    // Why some readers do not see a paragraph mark.
    [Flags]
    internal enum MarkState : byte
    {
        None = 0,
        Deleted = 1,
        Inserted = 2,
        Hidden = 4, // by some formatting
        HiddenNow = 8, // as formatted now
        HiddenBefore = 16, // as formatted before the tracked changes
    }

    // Order: for a break, the place of its paragraph in document order.
    internal readonly record struct Item(ItemKind Kind, TextSegment Segment, int Order = 0, MarkState Mark = MarkState.None);

    // Items [From, To) may be left out together.
    internal readonly record struct Group(int From, int To, Alternative Kind)
    {
        // Hidden: whether the run is hidden as formatted now, and as formatted before the tracked changes.
        public bool Now { get; init; }

        public bool Before { get; init; }

        // Branch: the namespaces this choice requires (none for the fallback) and those of each choice before it, as bits.
        public ulong Requires { get; init; }

        public ulong[]? Prior { get; init; }

        // Ruby: 0 for the guide text, 1 for the base.
        public int Ruby { get; init; }

        // ECMA-376 Part 3: a reader takes the first choice whose namespaces it all understands, otherwise the fallback.
        public bool TakenBy(ulong understood) => (Requires & ~understood) == 0 && Array.TrueForAll(Prior ?? [], p => (p & ~understood) != 0);
    }

    // More namespaces are required than can be told apart.
    public bool TooManyNamespaces { get; private set; }

    public List<Item> Items { get; } = [];

    public List<Group> Groups { get; } = [];

    // The place of the first paragraph in document order; chunks are redacted in this order.
    public int Order { get; private set; } = -1;

    // Every unit of one part, in document order of their first paragraph: a paragraph on its own, or a run of paragraphs that some reading joins.
    public static List<ReadingFlow> Build(MarkupNode root, HiddenStyles hidden, Func<MarkupNode, string?>? labels = null)
    {
        var builder = new Builder(hidden, labels);
        var top = new ReadingFlow();
        builder.Walk(root, top, default);
        builder.Finish(top);
        foreach (ReadingFlow flow in builder.Result)
        {
            flow.TooManyNamespaces = builder.Namespaces.Count > 64;
        }

        builder.Result.Sort(static (a, b) => a.Order.CompareTo(b.Order));
        return builder.Result;
    }

    private readonly record struct Scope(bool InContainer, bool Markup)
    {
        public bool ParagraphHidden { get; init; }

        public bool TableHidden { get; init; }

        public bool InDeletion { get; init; }

        public Capitals Caps { get; init; }

        // The styles that reach the runs here, now and before the tracked changes.
        public string? ParagraphStyle { get; init; }

        public string? EarlierParagraphStyle { get; init; }

        public string? TableStyle { get; init; }
    }

    private sealed class Builder(HiddenStyles hidden, Func<MarkupNode, string?>? labels)
    {
        private int _order;

        public List<ReadingFlow> Result { get; } = [];

        public Dictionary<string, int> Namespaces { get; } = new(StringComparer.Ordinal);

        public void Walk(MarkupNode parent, ReadingFlow flow, Scope scope)
        {
            Nesting.Check();
            int ruby = 0;
            List<ulong> prior = [];
            for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind != MarkupNodeKind.Element)
                {
                    // Vector text boxes and drawings hold their text directly in mixed content, not in leaf elements. White space
                    // with a line end in it is indentation.
                    if (scope.Markup && c.Kind == MarkupNodeKind.Text && c.InnerText is { } mixed && !(string.IsNullOrWhiteSpace(mixed) && mixed.Contains('\n')))
                    {
                        flow.Items.Add(new Item(ItemKind.Text, new TextSegment(c, mixed, false, false, scope.Caps)));
                    }

                    continue;
                }

                NsKind ns = Ns.Classify(c.NamespaceUriBytes);
                if (IsStory(c, ns))
                {
                    var story = new ReadingFlow();
                    Walk(c, story, new Scope(false, false) { TableHidden = scope.TableHidden, TableStyle = scope.TableStyle });
                    Finish(story);
                    continue;
                }

                TextRole role = OoxmlText.Classify(c, out string breakText);
                bool markup = IsMarkupContainer(c);
                if (role == TextRole.Container || markup)
                {
                    bool word = ns == NsKind.Wml;
                    var inner = new Scope(true, markup)
                    {
                        ParagraphHidden = word && ParagraphHidden(c, scope),
                        TableHidden = scope.TableHidden,
                        InDeletion = scope.InDeletion,
                        Caps = markup && StyledCase(c) ? AllCapitals : Capitals.None,
                        ParagraphStyle = word ? HiddenStyles.ParagraphStyle(c, earlier: false) : null,
                        EarlierParagraphStyle = word ? HiddenStyles.ParagraphStyle(c, earlier: true) : null,
                        TableStyle = scope.TableStyle,
                    };
                    int order = _order++;
                    string? label = word || ns == NsKind.Dml ? labels?.Invoke(c) : null;
                    if (scope.InContainer)
                    {
                        var nested = new ReadingFlow();
                        Label(nested, label);
                        Walk(c, nested, inner);
                        nested.Items.Add(new Item(ItemKind.Break, default, order));
                        Finish(nested);
                    }
                    else
                    {
                        Label(flow, label);
                        Walk(c, flow, inner);
                        MarkState mark = word ? Mark(c, inner) : MarkState.None;
                        flow.Items.Add(new Item(mark == MarkState.None ? ItemKind.Break : ItemKind.Join, default, order, mark));
                    }

                    continue;
                }

                int from = flow.Items.Count;
                Alternative kind = AlternativeOf(c, ns, scope);
                ulong requires = 0;
                ulong[]? earlierChoices = null;
                int side = 0;
                if (kind == Alternative.Branch)
                {
                    requires = Requires(c);
                    earlierChoices = [.. prior];
                    if (MarkupCompatibility.IsChoice(c))
                    {
                        prior.Add(requires);
                    }
                }
                else if (kind == Alternative.Ruby)
                {
                    side = ruby++;
                }
                Scope childScope = scope;
                if (kind == Alternative.Deleted)
                {
                    // Deleted text is accepted or rejected with the deletion around it, not on its own.
                    childScope = scope with { InDeletion = true };
                    if (scope.InDeletion && (c.LocalName.SequenceEqual("delText"u8) || c.LocalName.SequenceEqual("delInstrText"u8)))
                    {
                        kind = Alternative.None;
                    }
                }

                if (ns == NsKind.Wml && c.LocalName.SequenceEqual("tbl"u8) && TableHidden(c))
                {
                    childScope = childScope with { TableHidden = true };
                }

                if (ns == NsKind.Wml && c.LocalName.SequenceEqual("tbl"u8))
                {
                    childScope = childScope with { TableStyle = HiddenStyles.TableStyle(c) };
                }

                childScope = childScope with { Caps = childScope.Caps | CapitalsOf(c, ns, scope) };

                if (scope.InContainer && !scope.Markup && TryShownCharacters(c, ns, flow, childScope))
                {
                    // Handled: the characters are in attributes.
                }
                else

                if (scope.InContainer && !scope.Markup && role is TextRole.Leaf or TextRole.CodeLeaf)
                {
                    string raw = c.InnerText;
                    bool code = role == TextRole.CodeLeaf;
                    string? shown = ns is NsKind.Dml or NsKind.Wml ? ShownForms.DrawingText(c, raw) : null;
                    string text = !code && OoxmlText.IsSmlNode(c) ? EncodedText.DecodeX(raw) : shown ?? raw;
                    if (code && FieldText.Displayed(text) is { } display)
                    {
                        // What a button field shows is written in its instruction: it reads on with the text around the field.
                        flow.Items.Add(new Item(ItemKind.Text, new TextSegment(c, text[display..], false, false, scope.Caps) { Prefix = (shown is null ? text : raw)[..display], Stored = shown is null ? null : raw[display..] }));
                    }
                    else
                    {
                        flow.Items.Add(new Item(ItemKind.Text, new TextSegment(c, text, code, shown is null && !string.Equals(text, raw, StringComparison.Ordinal), scope.Caps) { Stored = shown is null ? null : raw }));
                    }
                }
                else if (scope.Markup && c.LocalName.SequenceEqual("br"u8))
                {
                    flow.Items.Add(new Item(ItemKind.Text, new TextSegment(default, "\n", false)));
                }
                else if (scope.InContainer && !scope.Markup && role == TextRole.Break)
                {
                    flow.Items.Add(new Item(ItemKind.Text, new TextSegment(default, breakText, false)));
                }
                else
                {
                    Walk(c, flow, childScope);
                }

                if (kind != Alternative.None && flow.Items.Count > from)
                {
                    var group = new Group(from, flow.Items.Count, kind) { Requires = requires, Prior = earlierChoices, Ruby = side };
                    if (kind == Alternative.Hidden && ns is NsKind.Wml or NsKind.Math)
                    {
                        (bool now, bool before) = hidden.RunHidden(c, scope.TableStyle, scope.ParagraphStyle, scope.EarlierParagraphStyle);
                        group = group with { Now = now, Before = before };
                    }
                    else if (kind == Alternative.Hidden)
                    {
                        group = group with { Now = true, Before = true };
                    }

                    flow.Groups.Add(group);
                }
            }
        }

        // The namespaces an mc:Choice names in Requires, as bits; a prefix that is not declared stands for itself.
        private ulong Requires(MarkupNode choice)
        {
            ulong bits = 0;
            foreach (string prefix in (choice.GetAttribute("Requires") ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
            {
                string name = choice.TryResolvePrefix(prefix, out string uri) ? uri : prefix;
                if (!Namespaces.TryGetValue(name, out int index))
                {
                    Namespaces[name] = index = Namespaces.Count;
                }

                bits |= 1UL << (index & 63);
            }

            return bits;
        }

        // A list label is read with and without the paragraph it numbers; it is not text that can be edited here.
        private static void Label(ReadingFlow flow, string? label)
        {
            if (!string.IsNullOrEmpty(label))
            {
                // Its level's formatting may show it in capitals, so it is read both ways.
                flow.Groups.Add(new Group(flow.Items.Count, flow.Items.Count + 1, Alternative.Label));
                flow.Items.Add(new Item(ItemKind.Text, new TextSegment(default, label, false, false, AllCapitals)));
            }
        }

        private const Capitals AllCapitals = Capitals.Maybe | Capitals.Now | Capitals.Before;

        private Capitals CapitalsOf(MarkupNode el, NsKind ns, Scope scope)
        {
            ReadOnlySpan<byte> n = el.LocalName;
            if (scope.Markup)
            {
                return StyledCase(el) ? AllCapitals : Capitals.None;
            }

            if (ns == NsKind.Dml)
            {
                // ECMA-376 Part 1 §21.1.2.3.9: a run's own cap overrides what its shape inherits.
                if (!(n.SequenceEqual("r"u8) || n.SequenceEqual("fld"u8)))
                {
                    return Capitals.None;
                }

                MarkupNode properties = Child(el, "rPr"u8);
                return (properties.IsNull ? null : RedactionSupport.Attr(properties, "cap")) switch
                {
                    "all" or "small" => AllCapitals,
                    null => hidden.DrawingCapitals ? Capitals.Maybe : Capitals.None,
                    _ => Capitals.None,
                };
            }

            return ns is NsKind.Wml or NsKind.Math && n.SequenceEqual("r"u8)
                ? hidden.RunCapitals(el, scope.TableStyle, scope.ParagraphStyle, scope.EarlierParagraphStyle)
                : Capitals.None;
        }

        // Whether a class or style property of drawing text may change its case.
        private static bool StyledCase(MarkupNode el) =>
            el.GetAttribute("class") is not null || el.GetAttribute("style") is { } style
                && (style.Contains("text-transform", StringComparison.OrdinalIgnoreCase) || style.Contains("font-variant", StringComparison.OrdinalIgnoreCase));

        // Symbols and the marks of mathematical objects are written in attributes, in reading order here.
        private bool TryShownCharacters(MarkupNode el, NsKind ns, ReadingFlow flow, Scope scope)
        {
            ReadOnlySpan<byte> n = el.LocalName;
            if ((ns == NsKind.Wml && n.SequenceEqual("sym"u8)) || n.SequenceEqual("symEx"u8))
            {
                // An unknown character still separates its neighbours; the check reports it.
                flow.Items.Add(new Item(ItemKind.Text, new TextSegment(el, ShownForms.Symbol(el) ?? "\uFFFD", false, false, scope.Caps)));
                return true;
            }

            if (ns != NsKind.Math)
            {
                return false;
            }

            if (n.SequenceEqual("d"u8))
            {
                MarkupNode properties = Child(el, "dPr"u8);
                Character(flow, properties, "begChr"u8, "(");
                bool first = true;
                for (MarkupNode e = el.FirstChild; !e.IsNull; e = e.NextSibling)
                {
                    if (e.Kind == MarkupNodeKind.Element && e.LocalName.SequenceEqual("e"u8))
                    {
                        if (!first)
                        {
                            Character(flow, properties, "sepChr"u8, "|");
                        }

                        first = false;
                        Walk(e, flow, scope);
                    }
                }

                Character(flow, properties, "endChr"u8, ")");
                return true;
            }

            if (n.SequenceEqual("nary"u8))
            {
                Character(flow, Child(el, "naryPr"u8), "chr"u8, "\u222B");
                Walk(el, flow, scope);
                return true;
            }

            if (n.SequenceEqual("acc"u8) || n.SequenceEqual("groupChr"u8))
            {
                Walk(el, flow, scope);
                bool accent = n.SequenceEqual("acc"u8);
                Character(flow, Child(el, accent ? "accPr"u8 : "groupChrPr"u8), "chr"u8, accent ? "\u0302" : "\u23DF");
                return true;
            }

            return false;
        }

        private static void Character(ReadingFlow flow, MarkupNode properties, ReadOnlySpan<byte> name, string standard)
        {
            MarkupNode element = properties.IsNull ? default : Child(properties, name);
            string text = element.IsNull ? standard : RedactionSupport.Attr(element, "val") ?? string.Empty;
            if (text.Length > 0)
            {
                flow.Items.Add(new Item(ItemKind.Text, new TextSegment(element, text, false)));
            }
        }

        // Cuts a flow at the breaks no alternative spans, so each piece is matched on its own.
        public void Finish(ReadingFlow flow)
        {
            int n = flow.Items.Count;
            if (n == 0)
            {
                return;
            }

            var spanned = new int[n + 1];
            foreach (Group g in flow.Groups)
            {
                spanned[g.From]++;
                spanned[g.To - 1]--;
            }

            // A break that ends a group can be left out with it, and then a mark before the group runs on past it.
            var passes = new HashSet<int>();
            foreach (Group g in flow.Groups)
            {
                if (g.From > 0 && flow.Items[g.From - 1].Kind == ItemKind.Join)
                {
                    passes.Add(g.To - 1);
                }
            }

            flow.Groups.Sort(static (a, b) => a.From.CompareTo(b.From));
            int depth = 0;
            int start = 0;
            int group = 0;
            for (int i = 0; i < n; i++)
            {
                depth += spanned[i];
                if (i < n - 1 && (flow.Items[i].Kind != ItemKind.Break || depth > 0 || passes.Contains(i)))
                {
                    continue;
                }

                var chunk = new ReadingFlow();
                for (int k = start; k <= i; k++)
                {
                    Item item = flow.Items[k];
                    chunk.Items.Add(item);
                    if (chunk.Order < 0 && item.Kind != ItemKind.Text)
                    {
                        chunk.Order = item.Order;
                    }
                }

                for (; group < flow.Groups.Count && flow.Groups[group].From <= i; group++)
                {
                    Group g = flow.Groups[group];
                    chunk.Groups.Add(g with { From = g.From - start, To = g.To - start });
                }

                Result.Add(chunk);
                start = i + 1;
            }
        }

        private Alternative AlternativeOf(MarkupNode el, NsKind ns, Scope scope)
        {
            ReadOnlySpan<byte> n = el.LocalName;
            switch (ns)
            {
                case NsKind.Wml:
                    if (n.SequenceEqual("del"u8) || n.SequenceEqual("moveFrom"u8) || n.SequenceEqual("delText"u8) || n.SequenceEqual("delInstrText"u8))
                    {
                        return Alternative.Deleted;
                    }

                    if (n.SequenceEqual("ins"u8) || n.SequenceEqual("moveTo"u8))
                    {
                        return Alternative.Inserted;
                    }

                    // The guide text above a base and the base itself are read separately as well as together.
                    if (n.SequenceEqual("rt"u8) || n.SequenceEqual("rubyBase"u8))
                    {
                        return Alternative.Ruby;
                    }

                    return n.SequenceEqual("r"u8) && RunHidden(el, scope) ? Alternative.Hidden : Alternative.None;
                case NsKind.Math:
                    return n.SequenceEqual("r"u8) && RunHidden(el, scope) ? Alternative.Hidden : Alternative.None;
                case NsKind.Mc:
                    return MarkupCompatibility.IsChoice(el) || MarkupCompatibility.IsFallback(el) ? Alternative.Branch : Alternative.None;
                case NsKind.Other:
                    if (scope.Markup)
                    {
                        return HiddenByAttribute(el) ? Alternative.Hidden : Alternative.None;
                    }

                    // A reader that does not know an extension element may drop it with what it holds (ECMA-376 Part 3).
                    return scope.InContainer ? Alternative.Other : Alternative.None;
                default:
                    return Alternative.None;
            }
        }

        // Style sheets are not resolved: anything a class or a style property could hide is read with and without.
        private static bool HiddenByAttribute(MarkupNode el)
        {
            if (el.GetAttribute("display") == "none" || el.GetAttribute("visibility") is "hidden" or "collapse" || el.GetAttribute("class") is not null
                || el.GetAttribute("opacity") == "0" || el.GetAttribute("fill-opacity") == "0" || el.GetAttribute("fill") == "none" || el.GetAttribute("font-size") == "0")
            {
                return true;
            }

            return el.GetAttribute("style") is { } style && (style.Contains("display", StringComparison.OrdinalIgnoreCase)
                || style.Contains("visibility", StringComparison.OrdinalIgnoreCase) || style.Contains("opacity", StringComparison.OrdinalIgnoreCase)
                || style.Contains("fill", StringComparison.OrdinalIgnoreCase) || style.Contains("font-size", StringComparison.OrdinalIgnoreCase));
        }

        private bool RunHidden(MarkupNode run, Scope scope)
        {
            if (scope.ParagraphHidden || scope.TableHidden || hidden.Everything)
            {
                return true;
            }

            (bool now, bool before) = hidden.RunHidden(run, scope.TableStyle, scope.ParagraphStyle, scope.EarlierParagraphStyle);
            if (now || before)
            {
                return true;
            }

            for (MarkupNode c = run.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element && c.LocalName.SequenceEqual("rPr"u8) && Ns.Classify(c.NamespaceUriBytes) == NsKind.Wml && hidden.Hides(c))
                {
                    return true;
                }
            }

            return false;
        }

        private bool ParagraphHidden(MarkupNode paragraph, Scope scope) =>
            hidden.Everything || scope.TableHidden || (Child(paragraph, "pPr"u8) is { IsNull: false } pPr && hidden.References(pPr, "pStyle"u8));

        private bool TableHidden(MarkupNode table) => Child(table, "tblPr"u8) is { IsNull: false } pr && hidden.References(pr, "tblStyle"u8);

        // ECMA-376 Part 1 §17.13.5: a tracked paragraph mark is recorded in w:pPr/w:rPr. Without its mark a paragraph runs into the next.
        private MarkState Mark(MarkupNode paragraph, Scope scope)
        {
            MarkState state = scope.ParagraphHidden ? MarkState.Hidden : MarkState.None;
            MarkupNode pPr = Child(paragraph, "pPr"u8);
            MarkupNode rPr = pPr.IsNull ? default : Child(pPr, "rPr"u8);
            (bool now, bool before) = hidden.RunHidden(pPr, scope.TableStyle, scope.ParagraphStyle, scope.EarlierParagraphStyle);
            if (now || before || (!rPr.IsNull && hidden.Hides(rPr)))
            {
                state |= MarkState.Hidden | (now ? MarkState.HiddenNow : 0) | (before ? MarkState.HiddenBefore : 0);
            }

            if (rPr.IsNull)
            {
                return state;
            }

            if (!Child(rPr, "del"u8).IsNull || !Child(rPr, "moveFrom"u8).IsNull)
            {
                state |= MarkState.Deleted;
            }

            if (!Child(rPr, "ins"u8).IsNull || !Child(rPr, "moveTo"u8).IsNull)
            {
                state |= MarkState.Inserted;
            }

            return state;
        }

        private static MarkupNode Child(MarkupNode el, ReadOnlySpan<byte> local)
        {
            for (MarkupNode c = el.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element && c.LocalName.SequenceEqual(local))
                {
                    return c;
                }
            }

            return default;
        }

        // Elements whose paragraphs never run into the paragraphs outside them.
        private static bool IsStory(MarkupNode el, NsKind ns)
        {
            if (ns != NsKind.Wml)
            {
                return false;
            }

            ReadOnlySpan<byte> n = el.LocalName;
            return n.SequenceEqual("body"u8) || n.SequenceEqual("tc"u8) || n.SequenceEqual("txbxContent"u8) || n.SequenceEqual("comment"u8)
                || n.SequenceEqual("footnote"u8) || n.SequenceEqual("endnote"u8) || n.SequenceEqual("hdr"u8) || n.SequenceEqual("ftr"u8) || n.SequenceEqual("docPartBody"u8);
        }
    }

    // Vector (VML) text boxes and SVG text elements: their runs are mixed content.
    public static bool IsMarkupContainer(MarkupNode el) =>
        (el.LocalName.SequenceEqual("textbox"u8) && el.NamespaceUriBytes.SequenceEqual("urn:schemas-microsoft-com:vml"u8) && HasNoWordContent(el))
        || (el.LocalName.SequenceEqual("text"u8) && el.NamespaceUriBytes.SequenceEqual("http://www.w3.org/2000/svg"u8));

    private static bool HasNoWordContent(MarkupNode textbox)
    {
        for (MarkupNode c = textbox.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            if (c.Kind == MarkupNodeKind.Element && c.LocalName.SequenceEqual("txbxContent"u8))
            {
                return false;
            }
        }

        return true;
    }
}
