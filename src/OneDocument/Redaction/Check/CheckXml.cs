using System.Linq;
using System.Globalization;
using System.Text;
using RecursiveAI.OneDocument.NumberFormats;
using V = RecursiveAI.OneDocument.Redaction.Check.CheckVocabulary;

namespace RecursiveAI.OneDocument.Redaction.Check;

// Judges one XML part: every value in it is searched; text that markup puts together is searched as a reader could see it; and markup
// that could put text together in a way this walk does not know is reported.
internal sealed class CheckXml
{
    private sealed class Field
    {
        public StringBuilder Instruction { get; } = new();

        public bool Separated { get; set; }

        public bool HasResult { get; set; }

        // A field inside the instruction has no stored result, so what the instruction builds is not known.
        public bool Unbuilt { get; set; }
    }

    private readonly ICheckSink _sink;
    private readonly CheckTerms _terms;
    private readonly CheckTerms.Removed _removed;
    private readonly CheckPackageFacts _facts;
    private readonly Action<string, string> _value;
    private readonly string _part;
    private readonly HashSet<CheckNode> _consumed = [];
    private readonly Stack<Field> _fields = new();

    // value is told of every attribute value and element text, for the containers that need to look inside one (base64).
    public CheckXml(string part, CheckPackageFacts facts, CheckTerms terms, CheckTerms.Removed removed, ICheckSink sink, Action<string, string> value)
    {
        _part = part;
        _facts = facts;
        _terms = terms;
        _removed = removed;
        _sink = sink;
        _value = value;
    }

    // Gets or sets a value saying that the part holds data of the writer's own, in any vocabulary, that no application shows by itself.
    public bool ForeignData { get; init; }

    // Gets the formula cells saved without a result that were calculated, and their results searched.
    public HashSet<(string Part, int Row, int Column)>? Calculated { get; init; }

    public void Run(CheckNode root)
    {
        string? family = root.Family;
        var flow = new List<Piece>();
        if (!ForeignData)
        {
            Walk(root, flow, []);
            Flush(flow);
            if (family == V.Sml && root.Name == "worksheet")
            {
                Cells(root);
            }
            else if (family == V.Sml && root.Name is "pivotCacheDefinition" or "pivotCacheRecords")
            {
                PivotNumbers(root);
            }
            else if (family == V.Chart || root.Name == "chartSpace")
            {
                ChartLabels(root);
            }
        }

        Values(root);
    }

    // Where the readings of an element are gathered instead of being searched.
    private HashSet<string>? _gathered;

    // Every way a paragraph or a cell's string reads, added to the given list.
    public static void Readings(CheckNode node, CheckPackageFacts facts, List<string> into)
    {
        var nothing = new CheckTerms([], OfficeLimits.Default);
        var walk = new CheckXml(string.Empty, facts, nothing, new CheckTerms.Removed(), Silent.Instance, static (_, _) => { }) { _gathered = new(StringComparer.Ordinal) };
        var flow = new List<Piece>();
        walk.Walk(node, flow, []);
        walk.Flush(flow);
        into.AddRange(walk._gathered);
    }

    private sealed class Silent : ICheckSink
    {
        public static readonly Silent Instance = new();

        public void Match(int index, string where, string kind)
        {
        }

        public void Copy(string where)
        {
        }

        public void Short()
        {
        }

        public void Unrecognised(string where, string what)
        {
        }

        public void FormatName(string where)
        {
        }
    }

    private void Unknown(string what) => _sink.Unrecognised(_part, what);

    private void FormatName(string name) => _terms.Search(name, _ => _sink.FormatName(_part));

    private bool IsProperties => _part.StartsWith("/docProps/", StringComparison.OrdinalIgnoreCase);

    // A bound date control shows the stored date in its own format, whatever the body showed before.
    private void AsDates(string stored)
    {
        if (stored.Length < 10 || stored[4] != '-' || !DateTime.TryParseExact(stored.AsSpan(0, 10), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date))
        {
            return;
        }

        foreach ((string format, string language) in _facts.BoundDates)
        {
            // Month and day names are only known here in English.
            if (!language.StartsWith("en", StringComparison.OrdinalIgnoreCase) && (format.Contains("MMM", StringComparison.Ordinal) || format.Contains("ddd", StringComparison.Ordinal)))
            {
                // A date is written with its day or its year: what has no digit in it is not asking for one.
                if (_terms.MayHoldDates || _removed.MayHoldDates)
                {
                    Unknown("a date that a bound control shows in words of another language");
                }

                continue;
            }

            try
            {
                Value(date.ToString(format.Length == 1 ? "%" + format : format, CultureInfo.InvariantCulture), "date as shown", search: true);
            }
            catch (FormatException)
            {
                Unknown("a date that a bound control shows in a format that is not known");
            }
        }
    }

    private static string Describe(CheckNode e) => e.Name.Length > 40 ? e.Name[..40] : e.Name;

    // Every name, attribute value and text, one by one.
    private void Values(CheckNode root)
    {
        var all = new StringBuilder();
        if (!ForeignData)
        {
            Extensions(root);
        }

        foreach (CheckNode e in root.Descendants())
        {
            string? family = e.Family;
            // Data of the writer's own may name things after what they hold; a name of a vocabulary the formats define cannot.
            bool ownName = family is null or "none";
            if (ownName)
            {
                Value(e.Name, "name", search: true);
            }
            else if (ForeignData)
            {
                FormatName(e.Name);
            }

            foreach ((string ns, string name, string value) in e.Attributes ?? [])
            {
                // Where text is put together, an attribute that is not understood could change what is shown.
                if (!ForeignData && V.Family(ns) is null && family is not null && e.Name is "p" or "pPr" or "r" or "rPr" or "t" or "fld" or "c" or "v" or "si" or "is")
                {
                    Unknown("attribute " + name + " of a namespace that is not known on <" + Describe(e) + ">");
                }

                if (ownName || V.Family(ns) is null)
                {
                    Value(name, "name", search: true);
                }
                else if (ForeignData)
                {
                    FormatName(name);
                }

                // What kind of content a package says it holds.
                if (e.Name is "Default" or "Override" && V.IsFormatKind(name, value))
                {
                    FormatName(value);
                    continue;
                }

                if (!ForeignData && V.IsDefinedValue(e.Name, name, value))
                {
                    continue;
                }

                bool content = ForeignData || V.IsContentAttribute(name) || !LooksNumeric(value);
                // The address of a row or cell names a place, whatever numbers it happens to hold.
                content &= !(family == V.Sml && name is "r" or "ref" or "sqref" or "spans" or "activeCell" or "topLeftCell" && V.IsAddress(value));
                // A word the schema fixes for this attribute (a style's type, the kind of a break) is the format's and nobody's text.
                if (!ForeignData && (CheckFormatValues.IsSetting(family, e.Name, ns, name, value) || FormatValues.IsFixedWord(e.Ns, e.Name, ns, name, value)))
                {
                    continue;
                }

                Value(value, "attribute", search: true, removed: content && (name != "val" || !LooksNumeric(value)), words: ForeignData || V.IsContentAttribute(name));
                if (name == "formatCode" || (e.Name == "numFmt" && name == "val"))
                {
                    Value(Literals(value), "format", search: true);
                }
            }

            string text = e.OwnText();
            if (text.Length > 0 && !(!ForeignData && CheckFormatValues.IsPlacement(e.Ns, e.Name, text)))
            {
                bool structural = V.IsBookkeeping(e.Ns, e.Name) || (e.Name == "v" && e.Attribute("t") == "s");

                // A formula's references and numbers are its pattern, not content: of a removed value, only what it quotes is looked for.
                if (V.IsFormula(e.Name) && family is V.Sml or V.Chart or "x-ext")
                {
                    structural = true;
                    foreach (string quoted in V.Quoted(text))
                    {
                        if (_removed.FoundIn(quoted, out bool slightly))
                        {
                            Removed(slightly);
                        }
                    }
                }
                Value(text, "text", search: !_consumed.Contains(e), removed: !structural && !_consumed.Contains(e));
                if (_consumed.Contains(e))
                {
                    _value(text, _part);
                }
                if (ForeignData)
                {
                    all.Append(text);
                }

                if (_facts.BoundDates.Count > 0 && (ForeignData || IsProperties))
                {
                    AsDates(text);
                }

                if (family == V.Sml && e.Name is "oddHeader" or "oddFooter" or "evenHeader" or "evenFooter" or "firstHeader" or "firstFooter")
                {
                    HeaderFooter(text);
                }
                else if (e.Name == "formatCode")
                {
                    Value(Literals(text), "format", search: true);
                }
            }
        }

        if (all.Length > 0)
        {
            Value(all.ToString(), "joined text", search: true, removed: false);
        }
    }

    // Markup of a namespace that is not known is data: every value in it is searched one by one, and here also run together, in the
    // order it is written, as whatever reads it might show it. Where it stands inside text, the walk has reported it.
    private void Extensions(CheckNode root)
    {
        var parents = new Stack<CheckNode>();
        if (root.Family is null)
        {
            Joined([root]);
            return;
        }

        parents.Push(root);
        var unknown = new List<CheckNode>();
        while (parents.TryPop(out CheckNode? parent))
        {
            unknown.Clear();
            foreach (CheckNode child in parent.Elements)
            {
                if (child.Family is null)
                {
                    unknown.Add(child);
                }
                else
                {
                    parents.Push(child);
                }
            }

            if (unknown.Count > 0)
            {
                Joined(unknown);
            }
        }
    }

    private void Joined(List<CheckNode> roots)
    {
        var texts = new StringBuilder();
        var spaced = new StringBuilder();
        var attributes = new StringBuilder();
        foreach (CheckNode e in roots.SelectMany(static r => r.Descendants()))
        {
            string text = e.OwnText();
            if (text.Length > 0)
            {
                texts.Append(text);
                spaced.Append(text).Append(' ');
            }

            if (e.Attributes is { Count: > 1 } several)
            {
                attributes.Clear();
                foreach ((string _, string _, string value) in several)
                {
                    attributes.Append(value);
                }

                Value(attributes.ToString(), "joined attributes", search: true, removed: false);
            }
        }

        Value(texts.ToString(), "joined text", search: true, removed: false);
        Value(spaced.ToString(), "joined text", search: true, removed: false);
    }

    private static bool LooksNumeric(string value) => value.Length > 0 && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out _);

    private void Value(string value, string kind, bool search, bool removed = true, bool words = true)
    {
        if (value.Length == 0)
        {
            return;
        }

        _gathered?.Add(value);
        if (search)
        {
            _terms.Search(value, i => _sink.Match(i, _part, kind));
            _value(value, _part);
        }

        if (search && value.Contains('\u202E', StringComparison.Ordinal))
        {
            Unknown("a character that shows the text after it backwards");
        }

        if (removed && _removed.FoundIn(value, out bool slight, words))
        {
            Removed(slight);
        }
    }

    private void Removed(bool slight)
    {
        if (slight)
        {
            _sink.Short();
            return;
        }

        _sink.Copy(_part);
    }

    private void Flush(List<Piece> flow)
    {
        if (flow.Count == 0)
        {
            return;
        }

        if (_gathered is not null)
        {
            // A field's instruction is not text of the paragraph; what it is given is taken from the instruction itself.
            _terms.Readings([.. flow.Where(static p => p.Features is null || Array.IndexOf(p.Features, "field-code") < 0)], text => _gathered.Add(text));
            flow.Clear();
            return;
        }

        _terms.SearchFlow(flow, i => _sink.Match(i, _part, "text"));
        if (_removed.Count > 0)
        {
            var all = new StringBuilder();
            var certain = new StringBuilder();
            foreach (Piece p in flow)
            {
                all.Append(p.Text);
                if (p.Certain)
                {
                    certain.Append(p.Text);
                }
            }

            // A short value has to be a whole paragraph or line; a long one may be anywhere. A short one found says nothing of the
            // rest, so the search goes on until a long one is found.
            bool done = false;
            void Find(string reading)
            {
                if (!done && _removed.FoundIn(reading, out bool slight))
                {
                    Removed(slight);
                    done = !slight;
                }
            }

            foreach (string line in all.ToString().Split('\n').Concat(certain.ToString().Split('\n')))
            {
                Find(line);
            }

            _terms.Readings(flow, Find);
        }

        flow.Clear();
    }

    private void NewFlow(CheckNode e, string[] features)
    {
        var flow = new List<Piece>();
        Children(e, flow, features);
        Flush(flow);
    }

    private void Children(CheckNode e, List<Piece> flow, string[] features)
    {
        foreach (CheckNode c in e.Elements)
        {
            Walk(c, flow, features);
        }
    }

    private static string[] With(string[] features, string one) => Array.IndexOf(features, one) >= 0 ? features : [.. features, one];

    private int _branches;

    // What stands in one branch of alternate content is read or passed over together; the number says which branch.
    private string[] Branch(string[] features, string name) =>
        [.. With(features, "mc:" + name), "#" + (++_branches).ToString(CultureInfo.InvariantCulture)];

    private string? _paragraphStyle;

    // Markup outside any paragraph.
    private void Walk(CheckNode e, List<Piece> flow, string[] features)
    {
        Nesting.Check();
        string? family = e.Family;
        switch (family)
        {
            case V.Wml:
                switch (e.Name)
                {
                    case "p":
                        WordParagraph(e, flow, features);
                        return;
                    case "body":
                        NewFlow(e, features);
                        return;
                    case "tc" or "txbxContent" or "footnote" or "endnote" or "comment" or "hdr" or "ftr" or "docPartBody":
                        NewFlow(e, features);
                        return;
                    case "r" or "t" or "delText" or "instrText" or "delInstrText":
                        // ECMA-376 Part 1 17.3: run content belongs to a paragraph; elsewhere nothing says how it reads.
                        if (e.Name != "r" || e.Elements.Any(static c => c.Name is not "rPr"))
                        {
                            Unknown("<" + e.Name + "> outside a paragraph");
                        }

                        return;
                    case "rPr" or "pPr" or "sdtPr" or "sdtEndPr" or "style" or "docDefaults" or "numbering" or "settings":
                        if (e.Name == "numbering")
                        {
                            NumberingLevels(e);
                        }

                        return;
                    case "tbl":
                        string? style = e.Child("tblPr")?.Child("tblStyle")?.Attribute("val");
                        Children(e, flow, style is not null && _facts.UncertainStyles.Contains(style) ? With(features, "table-style") : features);
                        return;
                    case "del" or "ins" or "moveFrom" or "moveTo":
                        Children(e, flow, With(features, e.Name));
                        return;
                    default:
                        Children(e, flow, features);
                        return;
                }

            case V.Dml:
                switch (e.Name)
                {
                    case "p":
                        DrawingParagraph(e, flow, features);
                        return;
                    case "txBody" or "rich" or "tc" or "txPr":
                        NewFlow(e, features);
                        return;
                    case "r" or "t" or "fld" when e.Name != "fld" || e.Elements.Any(static c => c.Name == "t"):
                        if (e.Name == "t" || e.Elements.Any(static c => c.Name == "t"))
                        {
                            Unknown("drawing <" + e.Name + "> outside a paragraph");
                        }

                        return;
                    default:
                        Children(e, flow, features);
                        return;
                }

            case V.Sml:
                switch (e.Name)
                {
                    case "si" or "is":
                        SheetString(e, features);
                        return;
                    case "text" when e.Elements.Any(static c => c.Name is "t" or "r"):
                        SheetString(e, features);
                        return;
                    default:
                        Children(e, flow, features);
                        return;
                }

            case V.Math:
                MathContent(e, flow, features);
                return;
            case V.Mc:
                Children(e, flow, e.Name is "Choice" or "Fallback" ? Branch(features, e.Name) : features);
                return;
            case V.Pml:
                if (e.Name == "txBody")
                {
                    NewFlow(e, features);
                }
                else
                {
                    Children(e, flow, features);
                }

                return;
            case V.Svg:
                if (e.Name == "svg")
                {
                    Svg(e);
                }

                return;
            default:
                if (e.Name is "txBody" or "rich" or "txbx")
                {
                    NewFlow(e, features);
                }
                else
                {
                    // A reader that does not know an element may pass over everything in it.
                    Children(e, flow, family is null ? With(features, "unknown") : features);
                }

                return;
        }
    }

    private static void Add(List<Piece> flow, string text, string[] features, string[]? alternatives = null) =>
        flow.Add(new Piece(text, features.Length == 0 && alternatives is null, features.Length == 0 ? null : features, alternatives));

    private Dictionary<HashSet<string>, string[]>? _relevant;

    // Labels a list may put before a paragraph. Which label a paragraph gets is not worked out: any of them may be read with it.
    private void Label(List<Piece> flow, HashSet<string> labels)
    {
        _relevant ??= [];
        if (!_relevant.TryGetValue(labels, out string[]? alternatives))
        {
            _relevant[labels] = alternatives = [.. labels.Where(_terms.Concerns).SelectMany(static l => (string[])[l, l + " "])];
        }

        if (alternatives.Length > 0)
        {
            flow.Add(new Piece(string.Empty, false, ["list-label"], alternatives));
        }
    }

    private void WordParagraph(CheckNode p, List<Piece> flow, string[] features)
    {
        CheckNode? properties = p.Child("pPr");
        string? style = properties?.Child("pStyle")?.Attribute("val");
        bool styleHides = style is null ? _facts.DefaultParagraphUncertain : _facts.UncertainStyles.Contains(style);
        string[] own = styleHides ? With(features, "style") : features;
        bool markUncertain = features.Length > 0 || styleHides;
        bool numbered = style is not null && _facts.NumberedStyles.Contains(style);
        foreach (CheckNode c in properties?.Elements ?? [])
        {
            if (!V.WordParagraphProperties.Contains(c.Name) || c.Family is null)
            {
                Unknown("paragraph property <" + Describe(c) + ">");
                markUncertain = true;
            }
            else if (c.Name == "numPr")
            {
                numbered = true;
            }
            else if (c.Name == "rPr")
            {
                markUncertain |= RunUncertain(c);
            }
            else if (c.Name == "framePr" && c.Attribute("dropCap") is { } cap && cap != "none")
            {
                // A drop cap is a paragraph of its own that reads as the first letter of the next one.
                markUncertain = true;
            }
        }

        CheckNode? earlier = properties?.Child("pPrChange")?.Child("pPr");
        numbered |= earlier?.Child("numPr") is not null || (earlier?.Child("pStyle")?.Attribute("val") is { } before && _facts.NumberedStyles.Contains(before));
        string? recorded = properties?.Child("numPr")?.Child("numberingChange")?.Attribute("original");
        if (recorded is { Length: > 0 })
        {
            flow.Add(new Piece(string.Empty, false, ["list-label"], [recorded, recorded + " "]));
        }
        else if (numbered)
        {
            Label(flow, _facts.WordLabels);
        }

        string? outer = _paragraphStyle;
        _paragraphStyle = style;
        WordInline(p, flow, own);
        _paragraphStyle = outer;
        if (!markUncertain)
        {
            flow.Add(new Piece("\n", true, Ends: true));
        }
    }

    private void WordInline(CheckNode parent, List<Piece> flow, string[] features)
    {
        Nesting.Check();
        foreach (CheckNode e in parent.Elements)
        {
            string? family = e.Family;
            if (family == V.Math)
            {
                MathContent(e, flow, features);
            }
            else if (family == V.Mc)
            {
                WordInline(e, flow, e.Name is "Choice" or "Fallback" ? Branch(features, e.Name) : features);
            }
            else if (family is V.Wml or "w-ext" && V.WordInline.Contains(e.Name))
            {
                if (e.Name is "bdo" or "dir" && e.Attribute("val") == "rtl")
                {
                    Unknown("text set to read in the other direction");
                }

                switch (e.Name)
                {
                    case "r":
                        WordRun(e, flow, features);
                        break;
                    case "pPr" or "sdtPr" or "sdtEndPr" or "smartTagPr" or "customXmlPr":
                        break;
                    case "fldSimple":
                        WordInline(e, flow, features);
                        FieldInstruction(e.Attribute("instr") ?? string.Empty, flow, features);
                        break;
                    default:
                        WordInline(e, flow, V.WordCertainWrappers.Contains(e.Name) || !e.Elements.Any() ? features : With(features, e.Name));
                        break;
                }
            }
            else if (family == "w-ext" && e.Name is "conflictIns" or "conflictDel" or "customXmlConflictInsRangeStart" or "customXmlConflictInsRangeEnd" or "customXmlConflictDelRangeStart" or "customXmlConflictDelRangeEnd")
            {
                WordInline(e, flow, With(features, e.Name));
            }
            else
            {
                Unknown("<" + Describe(e) + "> in a paragraph");
                WordInline(e, flow, With(features, "unknown"));
            }
        }
    }

    private bool RunUncertain(CheckNode properties)
    {
        foreach (CheckNode c in properties.Elements)
        {
            string? family = c.Family;
            if (family is not (V.Wml or "w-ext" or V.Mc or V.Math)
                || (family != V.Mc && !V.WordCertainProperties.Contains(c.Name) && !V.WordOtherProperties.Contains(c.Name)))
            {
                Unknown("run property <" + Describe(c) + ">");
            }
        }

        return CheckPackageFacts.WordRunHides(properties, _facts.UncertainStyles);
    }

    private void WordRun(CheckNode run, List<Piece> flow, string[] features)
    {
        CheckNode? properties = run.Child("rPr");
        bool styled = properties?.Child("rStyle") is null && _facts.DefaultRunUncertain;
        if ((properties is not null && RunUncertain(properties)) || styled)
        {
            features = With(features, "format:" + string.Join(',', properties?.Elements.Select(static c => c.Name).Order(StringComparer.Ordinal) ?? Enumerable.Empty<string>()));
        }

        // Direct formatting that switches hiding off overrides what a style says.
        if (properties?.Elements.Any(static c => c.Name == "vanish" && CheckPackageFacts.SwitchesHidingOff(c)) == true)
        {
            features = [.. features.Where(static f => f is not ("style" or "table-style"))];
        }

        features = Grouped(features, properties, styled);
        WordRunContent(run, flow, features);
    }

    // Text that only the hidden-text switches can keep from a reader is shown or hidden alike wherever the formatting is the same.
    // Colour and size hide against one background and not against another, so they are left to each run.
    private string[] Grouped(string[] features, CheckNode? properties, bool styled)
    {
        bool byStyle = Array.IndexOf(features, "style") >= 0;
        bool direct = features.Any(static f => f.StartsWith("format:", StringComparison.Ordinal));
        if ((!byStyle && !direct) || styled
            || (byStyle && (_paragraphStyle is null || _facts.FaintStyles.Contains(_paragraphStyle)))
            || (properties is not null && CheckPackageFacts.WordRunFaint(properties, _facts.FaintStyles)))
        {
            return features;
        }

        var key = new StringBuilder("#f").Append(byStyle ? _paragraphStyle : null);
        foreach (CheckNode property in properties?.Elements ?? [])
        {
            key.Append('|').Append(property.Ns).Append(' ').Append(property.Name);
            foreach ((string _, string name, string value) in property.Attributes ?? [])
            {
                key.Append(' ').Append(name).Append('=').Append(value);
            }
        }

        return [.. features, key.ToString()];
    }

    private void WordRunContent(CheckNode run, List<Piece> flow, string[] features)
    {
        Nesting.Check();
        foreach (CheckNode e in run.Elements)
        {
            string? family = e.Family;
            if (family == V.Mc)
            {
                WordRunContent(e, flow, e.Name is "Choice" or "Fallback" ? Branch(features, e.Name) : features);
                continue;
            }

            if (family is not (V.Wml or "w-ext") || !V.WordRun.Contains(e.Name))
            {
                Unknown("<" + Describe(e) + "> in a run");
                continue;
            }

            string[] inField = _fields.Count > 0 && !_fields.Peek().Separated ? With(features, "field-code") : features;
            switch (e.Name)
            {
                case "t" or "delText":
                    _consumed.Add(e);
                    if (_fields.Count > 0 && _fields.Peek().Separated && e.OwnText().Length > 0)
                    {
                        _fields.Peek().HasResult = true;
                    }

                    if (InSymbolFont(run))
                    {
                        // The letters stored are not the ones shown; both are searched.
                        Value(e.OwnText(), "text", search: true);
                        Text(flow, AsSymbols(e.OwnText()), inField);
                    }
                    else
                    {
                        Text(flow, e.OwnText(), inField);
                    }

                    break;
                case "instrText" or "delInstrText":
                    _consumed.Add(e);
                    if (_fields.Count > 0)
                    {
                        _fields.Peek().Instruction.Append(e.OwnText());
                    }

                    Text(flow, e.OwnText(), With(features, "field-code"));
                    break;
                case "tab" or "ptab":
                    Add(flow, "\t", inField);
                    break;
                case "br" or "cr":
                    Add(flow, "\n", inField);
                    break;
                case "noBreakHyphen":
                    Add(flow, "-", inField);
                    break;
                case "sym":
                    Symbol(flow, ParseHex(e.Attribute("char")), e.Attribute("font"), inField);
                    break;
                case "fldChar":
                    FieldCharacter(e.Attribute("fldCharType"), flow, features);
                    break;
                case "ruby":
                    foreach (CheckNode part in e.Elements)
                    {
                        if (part.Name is "rt" or "rubyBase")
                        {
                            WordInline(part, flow, part.Name == "rt" ? With(features, "ruby") : features);
                        }
                    }

                    break;
                case "drawing" or "pict" or "object":
                    NewFlow(e, features);
                    break;
            }
        }
    }

    private static bool InSymbolFont(CheckNode run) => run.Child("rPr")?.Child("rFonts") is { } fonts
        && (string.Equals(fonts.Attribute("ascii"), "Symbol", StringComparison.OrdinalIgnoreCase) || string.Equals(fonts.Attribute("hAnsi"), "Symbol", StringComparison.OrdinalIgnoreCase));

    private static string AsSymbols(string stored) => string.Create(stored.Length, stored, static (shown, text) =>
    {
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i] is >= '\uF000' and <= '\uF0FF' ? (char)(text[i] - 0xF000) : text[i];
            shown[i] = c is >= 'A' and <= 'Z' ? SymbolCapitals[c - 'A'] : c is >= 'a' and <= 'z' ? SymbolSmall[c - 'a'] : c;
        }
    });

    private static void Text(List<Piece> flow, string text, string[] features)
    {
        // Symbol fonts keep their characters in the private use area (F020 to F0FF).
        if (text.AsSpan().IndexOfAnyInRange('\uF020', '\uF0FF') >= 0)
        {
            Add(flow, text, features, [string.Create(text.Length, text, static (span, t) =>
            {
                for (int i = 0; i < span.Length; i++)
                {
                    span[i] = t[i] is >= '\uF020' and <= '\uF0FF' ? (char)(t[i] - 0xF000) : t[i];
                }
            })]);
            return;
        }

        Add(flow, text, features);
    }

    private static int ParseHex(string? value) =>
        int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int n) ? n : 0;

    // Adobe Symbol encoding (the public Unicode mapping table): what the letters show in the Symbol font.
    private const string SymbolCapitals = "\u0391\u0392\u03A7\u0394\u0395\u03A6\u0393\u0397\u0399\u03D1\u039A\u039B\u039C\u039D\u039F\u03A0\u0398\u03A1\u03A3\u03A4\u03A5\u03C2\u03A9\u039E\u03A8\u0396";
    private const string SymbolSmall = "\u03B1\u03B2\u03C7\u03B4\u03B5\u03C6\u03B3\u03B7\u03B9\u03D5\u03BA\u03BB\u03BC\u03BD\u03BF\u03C0\u03B8\u03C1\u03C3\u03C4\u03C5\u03D6\u03C9\u03BE\u03C8\u03B6";

    private void Symbol(List<Piece> flow, int code, string? font, string[] features)
    {
        if (code is <= 0 or > 0x10FFFF or (>= 0xD800 and <= 0xDFFF))
        {
            Unknown("a symbol without a readable character");
            return;
        }

        var readings = new List<string>();
        int low = code is >= 0xF000 and <= 0xF0FF ? code - 0xF000 : code;
        if (low != code && low >= 0x20)
        {
            readings.Add(((char)low).ToString());
        }

        if (string.Equals(font, "Symbol", StringComparison.OrdinalIgnoreCase))
        {
            if (low is >= 'A' and <= 'Z')
            {
                readings.Add(SymbolCapitals[low - 'A'].ToString());
            }
            else if (low is >= 'a' and <= 'z')
            {
                readings.Add(SymbolSmall[low - 'a'].ToString());
            }
        }

        flow.Add(new Piece(char.ConvertFromUtf32(code), false, features.Length == 0 ? ["symbol"] : features, readings.Count == 0 ? null : [.. readings]));
    }

    private void FieldCharacter(string? type, List<Piece> flow, string[] features)
    {
        switch (type)
        {
            case "begin":
                _fields.Push(new Field());
                break;
            case "separate" when _fields.Count > 0:
                _fields.Peek().Separated = true;
                break;
            case "end" when _fields.Count > 0:
                Field ended = _fields.Pop();
                if (_fields.Count > 0 && !_fields.Peek().Separated && !ended.HasResult)
                {
                    _fields.Peek().Unbuilt = true;
                }

                string instruction = ended.Instruction.ToString();
                if (ended.Unbuilt && instruction.TrimStart().StartsWith("SET ", StringComparison.OrdinalIgnoreCase))
                {
                    Unknown("a SET field built from a field without a stored result");
                }

                FieldInstruction(instruction, flow, features);
                break;
        }
    }

    // ECMA-376 Part 1 17.16.5: most fields show the result they keep. A few show something made from their instruction.
    private void FieldInstruction(string instruction, List<Piece> flow, string[] features)
    {
        string[] words = instruction.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 0)
        {
            return;
        }

        string type = words[0].StartsWith('=') ? "=" : words[0].ToUpperInvariant();
        if (type != "=" && (words.Length == 1 || !type.Any(char.IsAsciiLetter)))
        {
            // One word alone, or no name at all: nothing is computed or shown from the instruction.
            return;
        }

        if (PictureWritesWords(instruction))
        {
            Unknown("a field whose number format writes words");
        }

        switch (type)
        {
            case "MACROBUTTON" or "GOTOBUTTON":
                if (words.Length > 2)
                {
                    int at = instruction.IndexOf(words[1], instruction.IndexOf(words[0], StringComparison.Ordinal) + words[0].Length, StringComparison.Ordinal) + words[1].Length;
                    Add(flow, instruction[at..].Trim(), With(features, "field-text"));
                }

                break;
            case "SYMBOL" when words.Length > 1:
                int code = words[1].StartsWith("0x", StringComparison.OrdinalIgnoreCase) ? ParseHex(words[1][2..]) : CheckPackageFacts.Number(words[1], 0);
                Symbol(flow, code, instruction.Contains("Symbol\"", StringComparison.OrdinalIgnoreCase) || instruction.Contains("\\f Symbol", StringComparison.OrdinalIgnoreCase) ? "Symbol" : null, With(features, "field-text"));
                break;
            case "QUOTE":
                Add(flow, string.Join(' ', words.Skip(1).TakeWhile(static w => !w.StartsWith('\\'))).Replace("\"", string.Empty, StringComparison.Ordinal), With(features, "field-text"));

                // Several quoted pieces may be shown as one word.
                if (instruction.Split('"') is { Length: > 3 } pieces)
                {
                    Value(string.Concat(pieces.Where(static (_, i) => i % 2 == 1)), "quoted field text", search: true);
                }

                break;
            case "ADVANCE":
                break;
            default:
                if (!V.ResultFields.Contains(type))
                {
                    Unknown("a field of a type that is not known to show only its result");
                }

                break;
        }
    }

    // ECMA-376 Part 1 17.16.4.2: a numeric picture may hold text of its own, which shows when the field is updated.
    private static bool PictureWritesWords(string instruction)
    {
        int at = instruction.IndexOf("\\#", StringComparison.Ordinal);
        if (at < 0)
        {
            return false;
        }

        ReadOnlySpan<char> rest = instruction.AsSpan(at + 2).TrimStart();
        int end = rest.Length > 0 && rest[0] == '"' ? rest[1..].IndexOf('"') + 1 : rest.IndexOf(' ');
        ReadOnlySpan<char> picture = end > 0 ? rest[..end] : rest;
        foreach (char c in picture)
        {
            if (char.IsLetter(c) && c is not ('x' or 'X'))
            {
                return true;
            }
        }

        return false;
    }

    // A level's format writes the number it counts wherever a level text of its list asks for it. A format whose words or signs are not
    // worked out matters only where a list that is used asks for it, and only if what it writes could be part of what is searched for.
    private void NumberingLevels(CheckNode numbering)
    {
        var lists = new List<(string List, CheckNode Level)>();
        var numbers = new Dictionary<string, string>(StringComparer.Ordinal);
        bool indirect = false;
        foreach (CheckNode e in numbering.Elements)
        {
            indirect |= e.Name is not ("abstractNum" or "num" or "numPicBullet" or "numIdMacAtCleanup") || e.Child("numStyleLink") is not null;
            if (e.Name == "num" && e.Child("abstractNumId")?.Attribute("val") is { } list)
            {
                numbers[e.Attribute("numId") ?? string.Empty] = list;
                lists.AddRange(e.Descendants().Where(static l => l.Name == "lvl").Select(l => (list, l)));
            }
            else
            {
                string id = e.Name == "abstractNum" ? e.Attribute("abstractNumId") ?? string.Empty : string.Empty;
                lists.AddRange(e.Descendants().Where(static l => l.Name == "lvl").Select(l => (id, l)));
            }
        }

        var used = new HashSet<string>(_facts.UsedNumbers.Select(n => numbers.GetValueOrDefault(n) ?? string.Empty), StringComparer.Ordinal);
        var asked = new HashSet<(string, int)>();
        foreach ((string list, CheckNode level) in lists)
        {
            string text = level.Child("lvlText")?.Attribute("val") ?? string.Empty;
            // A level tied to a style is used by paragraphs that never name its number.
            if (used.Contains(list) && (level.Child("pStyle") is not null || _facts.UsedLevels.Contains(CheckPackageFacts.Number(level.Attribute("ilvl"), 0))))
            {
                for (int i = text.IndexOf('%'); i >= 0 && i + 1 < text.Length; i = text.IndexOf('%', i + 1))
                {
                    asked.Add((list, text[i + 1] - '1'));
                }
            }
        }

        foreach ((string list, CheckNode level) in lists)
        {
            foreach (CheckNode c in level.Elements)
            {
                if (c.Family != V.Mc && (!V.WordLevel.Contains(c.Name) || c.Family is null))
                {
                    Unknown("list level <" + Describe(c) + ">");
                }
            }

            foreach (CheckNode format in level.Descendants().Where(static c => c.Name == "numFmt"))
            {
                if (format.Attribute("val") is { } form and not ("decimal" or "decimalZero" or "bullet" or "none" or "upperLetter" or "lowerLetter" or "upperRoman" or "lowerRoman" or "ordinal")
                    && (indirect || asked.Contains((list, CheckPackageFacts.Number(level.Attribute("ilvl"), 0))))
                    && (!V.OtherScriptNumbers.Contains(form) || _terms.MayHoldOtherScripts))
                {
                    Unknown("a list number format that writes words or signs");
                }
            }
        }
    }

    private void MathContent(CheckNode e, List<Piece> flow, string[] features)
    {
        Nesting.Check();
        string? family = e.Family;
        if (family == V.Wml)
        {
            if (e.Name == "r")
            {
                WordRun(e, flow, features);
            }
            else if (e.Name != "rPr")
            {
                foreach (CheckNode c in e.Elements)
                {
                    MathContent(c, flow, With(features, e.Name));
                }
            }

            return;
        }

        if (family == V.Mc)
        {
            foreach (CheckNode c in e.Elements)
            {
                MathContent(c, flow, Branch(features, c.Name));
            }

            return;
        }

        if (family == V.Dml && e.Name == "rPr")
        {
            DrawingRunProperties(e);
            return;
        }

        if (family != V.Math || !V.MathElements.Contains(e.Name))
        {
            Unknown("<" + Describe(e) + "> in an equation");
            return;
        }

        if (e.Name == "t")
        {
            _consumed.Add(e);
            Add(flow, e.OwnText(), features);
            return;
        }

        if (e.Name.EndsWith("Pr", StringComparison.Ordinal))
        {
            return;
        }

        CheckNode? properties = e.Child(e.Name + "Pr");
        string? Character(string name, string otherwise) => properties?.Child(name) is { } n ? n.Attribute("val") ?? string.Empty : otherwise;
        string? after = null, between = null;
        if (e.Name == "d")
        {
            Add(flow, Character("begChr", "(")!, features);
            between = Character("sepChr", "|");
            after = Character("endChr", ")");
        }
        else if (e.Name is "nary" or "acc" or "groupChr" && Character("chr", string.Empty) is { Length: > 0 } sign)
        {
            Add(flow, sign, With(features, "math-sign"));
        }

        bool first = true;
        foreach (CheckNode c in e.Elements)
        {
            if (between is not null && c.Name == "e")
            {
                if (!first)
                {
                    Add(flow, between, features);
                }

                first = false;
            }

            MathContent(c, flow, features);
        }

        if (after is not null)
        {
            Add(flow, after, features);
        }
    }

    private void DrawingParagraph(CheckNode p, List<Piece> flow, string[] features)
    {
        CheckNode? properties = p.Child("pPr");
        if (properties?.Child("buNone") is null)
        {
            Label(flow, _facts.DrawingLabels);
        }

        if (_facts.DrawingDefaultsUncertain)
        {
            features = With(features, "inherited-format");
        }

        DrawingContent(p, flow, features);
        flow.Add(new Piece("\n", true, Ends: true));
    }

    private void DrawingContent(CheckNode parent, List<Piece> flow, string[] features)
    {
        Nesting.Check();
        foreach (CheckNode e in parent.Elements)
        {
            string? family = e.Family;
            if (family == V.Mc)
            {
                DrawingContent(e, flow, e.Name is "Choice" or "Fallback" ? Branch(features, e.Name) : features);
            }
            else if (family == V.Math || e.Name is "oMath" or "oMathPara")
            {
                MathContent(e, flow, features);
            }
            else if (family == "draw-ext" && e.Name == "m")
            {
                DrawingContent(e, flow, features);
            }
            else if (family != V.Dml || !V.DrawingParagraph.Contains(e.Name))
            {
                Unknown("<" + Describe(e) + "> in a drawing paragraph");
                DrawingContent(e, flow, With(features, "unknown"));
            }
            else if (e.Name == "pPr")
            {
                foreach (CheckNode c in e.Elements)
                {
                    if (!V.DrawingParagraphChildren.Contains(c.Name) || c.Family is null)
                    {
                        Unknown("drawing paragraph property <" + Describe(c) + ">");
                    }
                }
            }
            else if (e.Name == "br")
            {
                Add(flow, "\n", features);
            }
            else if (e.Name is "r" or "fld")
            {
                string[] run = features;
                foreach (CheckNode c in e.Elements)
                {
                    if (!V.DrawingRun.Contains(c.Name) || c.Family is null)
                    {
                        Unknown("<" + Describe(c) + "> in a drawing run");
                    }
                    else if (c.Name == "rPr")
                    {
                        DrawingRunProperties(c);
                        if (CheckPackageFacts.DrawingRunHides(c))
                        {
                            run = With(run, "format:drawing");
                        }
                    }
                }

                if (e.Child("t") is { } t)
                {
                    _consumed.Add(t);
                    string[] own = e.Name == "fld" ? With(run, "slide-field") : run;
                    bool symbols = e.Child("rPr")?.Elements.Any(static f => f.Name is "latin" or "sym" && f.Attribute("typeface") == "Symbol") == true;
                    if (symbols)
                    {
                        foreach (char c in t.OwnText())
                        {
                            Symbol(flow, c, "Symbol", own);
                        }
                    }
                    else
                    {
                        Text(flow, t.OwnText(), own);
                    }
                }
            }
        }
    }

    private void DrawingRunProperties(CheckNode properties)
    {
        foreach ((string ns, string name, string _) in properties.Attributes ?? [])
        {
            if (ns.Length == 0 && !V.DrawingRunAttributes.Contains(name))
            {
                Unknown("drawing run attribute " + name);
            }
        }

        foreach (CheckNode child in properties.Elements)
        {
            if (child.Family != V.Mc && (child.Family is null || !V.DrawingRunChildren.Contains(child.Name)))
            {
                Unknown("drawing run property <" + Describe(child) + ">");
            }
        }
    }

    private void SheetString(CheckNode item, string[] features)
    {
        var flow = new List<Piece>();
        SheetContent(item, flow, features);
        Flush(flow);
    }

    private void SheetContent(CheckNode item, List<Piece> flow, string[] features)
    {
        Nesting.Check();
        foreach (CheckNode e in item.Elements)
        {
            if (e.Family == V.Mc)
            {
                SheetContent(e, flow, e.Name is "Choice" or "Fallback" ? Branch(features, e.Name) : features);
            }
            else if (e.Family != V.Sml || !V.SheetString.Contains(e.Name))
            {
                Unknown("<" + Describe(e) + "> in a cell's text");
            }
            else if (e.Name == "t")
            {
                _consumed.Add(e);
                Text(flow, CheckPackageFacts.Unescape(e.OwnText()), features);
            }
            else if (e.Name == "r")
            {
                foreach (CheckNode c in e.Elements)
                {
                    if (!V.SheetRun.Contains(c.Name) || c.Family is null)
                    {
                        Unknown("<" + Describe(c) + "> in a cell's run");
                    }
                    else if (c.Name == "t")
                    {
                        _consumed.Add(c);
                        Text(flow, CheckPackageFacts.Unescape(c.OwnText()), features);
                    }
                    else
                    {
                        foreach (CheckNode property in c.Elements)
                        {
                            if (!V.SheetRunProperties.Contains(property.Name) || property.Family is null)
                            {
                                Unknown("cell run property <" + Describe(property) + ">");
                            }
                        }
                    }
                }
            }
            else if (e.Name == "rPh" && e.Child("t") is { } phonetic)
            {
                _consumed.Add(phonetic);
                Value(phonetic.OwnText(), "phonetic", search: true);
            }
        }
    }

    // What each cell shows: its stored value, the shared string it names, and the value as its number formats write it.
    private void Cells(CheckNode sheet)
    {
        var conditions = new List<(List<(int, int, int, int)> Ranges, NumberFormat? Format, CheckShownFormat? Doubt)>();
        foreach (CheckNode condition in sheet.Descendants().Where(static e => e.Name == "conditionalFormatting"))
        {
            string ranges = condition.Attribute("sqref") ?? condition.Child("sqref")?.OwnText() ?? string.Empty;
            var areas = new List<(int, int, int, int)>();
            foreach (string area in ranges.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                if (CellRangeRegion.TryParse(area, out int r1, out int c1, out int r2, out int c2))
                {
                    areas.Add((r1, c1, r2, c2));
                }
            }

            foreach (CheckNode e in condition.Descendants())
            {
                string? code = e.Name == "cfRule" && int.TryParse(e.Attribute("dxfId"), out int dxf) && dxf >= 0 && dxf < _facts.DifferentialFormats.Count
                    ? _facts.DifferentialFormats[dxf]
                    : e.Name == "numFmt" ? e.Attribute("formatCode") : null;
                if (code is not null)
                {
                    conditions.Add((areas, NumberFormat.TryParse(code, out NumberFormat? format, out _) ? format : null, CheckShownFormat.Doubt(code)));
                }
            }
        }

        int row = 0;
        foreach (CheckNode r in sheet.Child("sheetData")?.Elements ?? [])
        {
            row = CheckPackageFacts.Number(r.Attribute("r"), row + 1);
            int column = 0;
            foreach (CheckNode c in r.Elements)
            {
                column++;
                if (c.Attribute("r") is { } reference && CellRangeRegion.TryParseCell(reference, out _, out int named))
                {
                    column = named;
                }

                string type = c.Attribute("t") ?? "n";
                if (c.Name != "c" || c.Family is null || !V.SheetCellTypes.Contains(type))
                {
                    Unknown("a cell of a kind that is not known");
                    continue;
                }

                foreach (CheckNode child in c.Elements)
                {
                    if (!V.SheetCell.Contains(child.Name) || child.Family is null)
                    {
                        Unknown("<" + Describe(child) + "> in a cell");
                    }
                }

                if (c.Child("f")?.OwnText() is { } formula && formula.Contains("HYPERLINK", StringComparison.OrdinalIgnoreCase))
                {
                    // The link a reader sees on pointing at the cell is put together from the quoted pieces.
                    string[] quoted = formula.Split('"');
                    Value(string.Concat(quoted.Where(static (_, i) => i % 2 == 1)), "link built by a formula", search: true);
                }

                CheckNode? v = c.Child("v");
                int style = CheckPackageFacts.Number(c.Attribute("s"), 0);
                CheckShownFormat? doubt = style >= 0 && style < _facts.CellDoubts.Count ? _facts.CellDoubts[style] : null;
                if (v is null && doubt is not null && c.Child("f") is not null)
                {
                    Unknown("a calculated value under a number format whose shown text is not worked out here");
                }
                if (c.Child("f") is not null && v is null && type != "inlineStr" && Calculated?.Contains((_part, row, column)) != true)
                {
                    // The application works the value out when it opens the file; there is nothing to check.
                    // A formula that is one reference shows what another cell stores, which is searched where it is.
                    if (!(CheckPackageFacts.Number(c.Attribute("s"), 0) == 0
                        && (IsOneReference(c.Child("f")!.OwnText()) || (_terms.OnlyWords && GivesNumbersOnly(c.Child("f")!.OwnText())))))
                    {
                        Unknown("a formula without a stored result");
                    }
                }

                if (v is null)
                {
                    continue;
                }

                _consumed.Add(v);
                string stored = v.OwnText();
                NumberFormat? format = style >= 0 && style < _facts.CellFormats.Count ? _facts.CellFormats[style] : null;
                if (type == "s")
                {
                    if (int.TryParse(stored, out int index) && index >= 0 && index < _facts.SharedStrings.Count)
                    {
                        if (format is not null)
                        {
                            Shown(format.FormatText(_facts.SharedStrings[index]));
                        }
                    }
                    else
                    {
                        Unknown("a cell naming a shared string that is not there");
                    }

                    continue;
                }

                Value(stored, "cell", search: true);
                double number = 0;
                bool numeric = type == "n" && double.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out number) && double.IsFinite(number);

                // ECMA-376 Part 1 18.18.11: a date may be stored as its ISO 8601 text; it is shown through the cell's format like any other.
                if (type == "d")
                {
                    numeric = IsoSerial(stored, _facts.DateSystem == DateSystem.Date1904, out number);
                    if (!numeric)
                    {
                        Unknown("a date that cannot be read");
                    }
                    else if (format is null || format == NumberFormat.General)
                    {
                        Shown(NumberFormat.Parse("m/d/yyyy").Format(number, new FormatOptions(_facts.DateSystem)));
                    }
                }

                if (numeric)
                {
                    var options = new FormatOptions(_facts.DateSystem);
                    if (format is not null)
                    {
                        Shown(format.Format(number, options));
                    }

                    Doubted(doubt, number, row, column);
                    foreach ((List<(int R1, int C1, int R2, int C2)> areas, NumberFormat? conditional, CheckShownFormat? also) in conditions)
                    {
                        if (areas.Any(a => row >= a.R1 && row <= a.R2 && column >= a.C1 && column <= a.C2))
                        {
                            if (conditional is not null)
                            {
                                Shown(conditional.Format(number, options));
                            }

                            Doubted(also, number, row, column);
                        }
                    }
                }
                else if (type is "str" && format is not null)
                {
                    Shown(format.FormatText(stored));
                }
            }
        }

        void Doubted(CheckShownFormat? doubt, double number, int row, int column)
        {
            if (doubt is not null && _terms.Could(term => doubt.CouldShow(term, number, _facts.DateSystem == DateSystem.Date1904)))
            {
                Unknown("cell " + Calc.RefSyntax.ColumnName(column) + row.ToString(CultureInfo.InvariantCulture) + ", whose number format may show what is searched for in a way not worked out here");
            }
        }

        void Shown(string text)
        {
            _terms.Search(text, i => _sink.Match(i, _part, "cell as shown"));
            if (_removed.FoundIn(text, out bool slight))
            {
                Removed(slight);
            }
        }
    }

    public static bool IsoSerial(string text, bool date1904, out double serial)
    {
        bool time = text.Length > 2 && text[2] == ':';
        serial = 0;
        if (!DateTime.TryParse(time ? "1899-12-30T" + text : text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out DateTime value))
        {
            return false;
        }

        serial = time ? value.TimeOfDay.TotalDays : value.ToOADate() - (date1904 ? 1462 : value < new DateTime(1900, 3, 1) ? 1 : 0);
        return serial >= 0;
    }

    private static readonly System.Buffers.SearchValues<char> TextInFormula = System.Buffers.SearchValues.Create("\"&{[");

    private static bool IsOneReference(string formula) => System.Text.RegularExpressions.Regex.IsMatch(formula,
        @"^([A-Za-z0-9_.]+!|'[^'\[]+'!)?\$?[A-Za-z]{1,3}\$?[0-9]{1,7}$", System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    // A formula made of arithmetic and functions that return numbers or truth values cannot show words.
    private static bool GivesNumbersOnly(string formula)
    {
        if (formula.Length == 0 || formula.AsSpan().IndexOfAny(TextInFormula) >= 0)
        {
            return false;
        }

        foreach (System.Text.RegularExpressions.ValueMatch call in System.Text.RegularExpressions.Regex.EnumerateMatches(formula, @"[A-Za-z_\\][A-Za-z0-9_.]*(?=\s*\()", System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1)))
        {
            if (!V.NumberFunctions.Contains(formula.Substring(call.Index, call.Length).ToUpperInvariant()))
            {
                return false;
            }
        }

        // A name that is not a cell reference or a function may stand for anything.
        return !System.Text.RegularExpressions.Regex.IsMatch(formula, @"(?<![A-Za-z0-9_.$])(?![A-Za-z]{1,3}[0-9]{1,7}(?![A-Za-z0-9_.]))(?!TRUE\b|FALSE\b)[A-Za-z_\\][A-Za-z0-9_.]*(?![A-Za-z0-9_.]|\s*[\(:])", System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    }

    // A pivot table may show a cached number under the format of its field; which field is not worked out.
    private void PivotNumbers(CheckNode cache)
    {
        foreach (CheckNode n in cache.Descendants())
        {
            double number = 0;
            if ((n.Name == "n" && double.TryParse(n.Attribute("v"), NumberStyles.Float, CultureInfo.InvariantCulture, out number) && double.IsFinite(number))
                || (n.Name == "d" && n.Attribute("v") is { } date && IsoSerial(date, _facts.DateSystem == DateSystem.Date1904, out number)))
            {
                if (_facts.PivotDoubts.Exists(doubt => _terms.Could(term => doubt.CouldShow(term, number, _facts.DateSystem == DateSystem.Date1904))))
                {
                    Unknown("a pivot cache value whose number format may show what is searched for in a way not worked out here");
                }

                foreach (NumberFormat format in _facts.PivotFormats)
                {
                    Value(format.Format(number, new FormatOptions(_facts.DateSystem)), "cached value as shown", search: true);
                }
            }
        }
    }

    // ECMA-376 Part 1 18.3.1.46: a header or footer is one string with formatting and field codes among its text.
    private void HeaderFooter(string text)
    {
        var shown = new StringBuilder();
        var named = new List<int>();
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] != '&' || i + 1 >= text.Length)
            {
                shown.Append(text[i]);
                continue;
            }

            char code = text[++i];
            if (code == '&')
            {
                shown.Append('&');
            }
            else if (code == '"')
            {
                int end = text.IndexOf('"', i + 1);
                i = end < 0 ? text.Length : end;
            }
            else if (char.IsAsciiDigit(code))
            {
                while (i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))
                {
                    i++;
                }
            }
            else if (code == 'K')
            {
                i = Math.Min(text.Length, i + 6);
            }
            else if (code == 'A')
            {
                named.Add(shown.Length);
            }
        }

        string plain = shown.ToString();
        Value(plain, "header or footer", search: true);
        if (named.Count > 0 && _facts.SheetNames.Count > 1024)
        {
            Unknown("a header naming its sheet in a workbook of more sheets than are tried");
        }

        foreach (string sheet in _facts.SheetNames.Take(1024))
        {
            var with = new StringBuilder(plain);
            for (int i = named.Count - 1; i >= 0; i--)
            {
                with.Insert(named[i], sheet);
            }

            if (named.Count > 0)
            {
                Value(with.ToString(), "header or footer", search: true);
            }
        }
    }

    // A chart shows its cached numbers under formats written beside them; any of them may apply to any number.
    private void ChartNumbers(CheckNode chart)
    {
        var codes = new HashSet<string>(StringComparer.Ordinal);
        var numbers = new HashSet<double>();
        foreach (CheckNode e in chart.Descendants())
        {
            if (e.Attribute("formatCode") is { } attribute)
            {
                codes.Add(attribute);
            }

            if (e.Name == "formatCode")
            {
                codes.Add(e.OwnText());
            }
            else if (e.Name is "v" or "pt" && double.TryParse(e.OwnText(), NumberStyles.Float, CultureInfo.InvariantCulture, out double number) && double.IsFinite(number))
            {
                numbers.Add(number);
            }
        }

        codes.Remove("General");
        if ((long)codes.Count * numbers.Count > 2_000_000)
        {
            Unknown("a chart with more numbers and formats than are tried");
            return;
        }

        bool date1904 = _facts.DateSystem == DateSystem.Date1904;
        foreach (string code in codes)
        {
            NumberFormat? format = NumberFormat.TryParse(code, out NumberFormat? parsed, out _) ? parsed : null;
            CheckShownFormat? doubt = CheckShownFormat.Doubt(code);
            foreach (double number in numbers)
            {
                if (format is not null)
                {
                    Value(format.Format(number, new FormatOptions(_facts.DateSystem)), "chart number as shown", search: true);
                }

                if (doubt is not null && _terms.Could(term => doubt.CouldShow(term, number, date1904)))
                {
                    Unknown("a chart number whose format may show what is searched for in a way not worked out here");
                    break;
                }
            }
        }
    }

    // A data label can put the series name, the category and the value side by side.
    private void ChartLabels(CheckNode chart)
    {
        ChartNumbers(chart);
        List<CheckNode> labels = [.. chart.Descendants().Where(static e => e.Name is "dLbls" or "dLbl" or "dataLabels")];
        if (labels.Count == 0)
        {
            return;
        }

        var separators = new HashSet<string>(StringComparer.Ordinal) { ", ", " ", "\n" };
        foreach (CheckNode separator in chart.Descendants().Where(static e => e.Name == "separator"))
        {
            separators.Add(separator.OwnText());
        }

        foreach (CheckNode series in chart.Descendants().Where(static e => e.Name == "ser"))
        {
            static List<string> Points(CheckNode? e) => e is null ? [] : [.. e.Descendants().Where(static d => d.Name == "v").Select(static d => d.OwnText())];
            List<string> names = Points(series.Child("tx"));
            List<string> categories = Points(series.Child("cat") ?? series.Child("xVal"));
            List<string> values = Points(series.Child("val") ?? series.Child("yVal"));
            int count = Math.Max(categories.Count, values.Count);
            if ((long)count * separators.Count > 200_000)
            {
                Unknown("a chart with more data labels than are tried");
                return;
            }

            foreach (string separator in separators)
            {
                for (int i = 0; i < count; i++)
                {
                    var flow = new List<Piece>(5);
                    foreach (string one in (string[])[names.Count > 0 ? names[0] : string.Empty, i < categories.Count ? categories[i] : string.Empty, i < values.Count ? values[i] : string.Empty])
                    {
                        flow.Add(new Piece(one, false, ["label-part"]));
                        if (separator.Length > 0)
                        {
                            flow.Add(new Piece(separator, true));
                        }
                    }

                    _terms.SearchFlow(flow, m => _sink.Match(m, _part, "chart label"));
                }
            }
        }
    }

    private void Svg(CheckNode svg)
    {
        var all = new List<Piece>();
        var placed = new List<(double Y, double X, string Text)>();
        foreach (CheckNode e in svg.Descendants())
        {
            if (e.Family == V.Svg && !V.SvgElements.Contains(e.Name))
            {
                Unknown("drawing element <" + Describe(e) + ">");
            }
            else if (e.Name == "style" && !HarmlessStyles(e.OwnText()))
            {
                Unknown("a style sheet that may change the text shown");
            }
            else if (e.Attribute("style") is { } inline && !HarmlessStyles("{" + inline + "}"))
            {
                Unknown("a style that may change the text shown");
            }
            else if (e.Name == "text")
            {
                var flow = new List<Piece>();
                SvgText(e, flow);
                _terms.SearchFlow(flow, i => _sink.Match(i, _part, "drawing text"));
                all.AddRange(flow);
                placed.Add((Coordinate(e, "y"), Coordinate(e, "x"), string.Concat(flow.Select(static p => p.Text))));
            }
        }

        // Some writers give every word, or letter, its own text element.
        _terms.SearchFlow([.. all.Select(static p => p with { Certain = true })], i => _sink.Match(i, _part, "drawing text"));

        // Text is drawn where it is placed, whatever order it is written in.
        _terms.SearchFlow([.. placed.OrderBy(static p => p.Y).ThenBy(static p => p.X).Select(static p => new Piece(p.Text, true))], i => _sink.Match(i, _part, "drawing text"));
    }

    private static double Coordinate(CheckNode text, string name)
    {
        foreach (CheckNode e in text.Descendants())
        {
            if (e.Attribute(name) is { } v && double.TryParse(v.Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).FirstOrDefault(), NumberStyles.Float, CultureInfo.InvariantCulture, out double at))
            {
                return at;
            }
        }

        return 0;
    }

    private static bool HarmlessStyles(string css)
    {
        if (css.Contains('\\', StringComparison.Ordinal) || css.Contains('@', StringComparison.Ordinal))
        {
            return false;
        }

        foreach (System.Text.RegularExpressions.Match property in System.Text.RegularExpressions.Regex.Matches(css, @"(?<=[{;]\s*)[-A-Za-z]+(?=\s*:)", System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1)))
        {
            if (!V.HarmlessCss.Contains(property.Value.ToLowerInvariant()))
            {
                return false;
            }
        }

        return true;
    }

    private static void SvgText(CheckNode e, List<Piece> flow)
    {
        Nesting.Check();
        foreach (CheckNode c in e.Children ?? [])
        {
            if (c.Text is { } text)
            {
                flow.Add(new Piece(text, false, [e.Name]));
            }
            else
            {
                SvgText(c, flow);
            }
        }
    }

    // The words a number format writes around a value, without its quoting.
    private static string Literals(string code)
    {
        var sb = new StringBuilder(code.Length);
        for (int i = 0; i < code.Length; i++)
        {
            char c = code[i];
            if (c == '\\' && i + 1 < code.Length)
            {
                sb.Append(code[++i]);
            }
            else if (c is '_' or '*')
            {
                i++;
            }
            else if (c == '[')
            {
                int end = code.IndexOf(']', i);
                i = end < 0 ? code.Length : end;
            }
            else if (c != '"')
            {
                sb.Append(c);
            }
        }

        return sb.ToString();
    }
}
