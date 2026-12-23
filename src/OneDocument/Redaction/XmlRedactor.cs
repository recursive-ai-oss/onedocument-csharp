using System.Linq;
using System.Security;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// Removes matches from one XML part: paragraph-like containers across runs, then every remaining text node, attribute value, comment and
// processing instruction. Only the edited nodes change; everything else in the part keeps its bytes.
internal sealed class XmlRedactor
{
    private readonly RedactionContext _ctx;
    private readonly string _location;
    private readonly string _category;
    private readonly HashSet<MarkupNode> _handled = [];
    private readonly HiddenStyles _hidden;
    private readonly List<(int Start, int Length)> _spans = [];
    private readonly HashSet<MarkupNode> _changed = [];
    private List<string>? _chartCodes;
    private int _count;

    public XmlRedactor(RedactionContext ctx, HiddenStyles hidden, string location, string category)
    {
        _hidden = hidden;
        _ctx = ctx;
        _location = location;
        _category = category;
    }

    public int Count => _count;

    // The list label a paragraph of this part is shown with, if any.
    public Func<MarkupNode, string?>? Labels { get; init; }

    // Pictures that show content of this part as it was before matches were removed, by relationship id.
    public List<string> StalePreviews { get; } = [];

    public void Run(MarkupDocument doc)
    {
        MarkupNode root = doc.Root;
        if (root.IsNull)
        {
            return;
        }

        foreach (ReadingFlow flow in ReadingFlow.Build(doc.DocumentNode, _hidden, Labels))
        {
            Unit(flow);
        }

        Generic(doc.DocumentNode);
        _ctx.Report.Add(_category, _location, _count);
        if (_count > 0)
        {
            _ctx.ChangedParts.Add(_location);
        }

        if (_changed.Count > 0)
        {
            FallbackPictures(doc.DocumentNode);
            _ctx.Report.Add("field-unlinked", _location, FieldText.Unlink(doc.DocumentNode, _changed));
            UnlinkSlideFields();
        }
    }

    private void Unit(ReadingFlow flow)
    {
        TextSegment[] segs = [.. flow.Items.Where(static i => i.Kind == ReadingFlow.ItemKind.Text).Select(static i => i.Segment)];
        if (segs.Length == 0)
        {
            return;
        }

        foreach (MarkupNode leaf in segs.Select(static s => s.Leaf))
        {
            if (!leaf.IsNull)
            {
                _handled.Add(leaf);
            }
        }

        var replacement = new string?[segs.Length];
        if (flow.Groups.Count == 0 && flow.Items.TrueForAll(static i => i.Kind != ReadingFlow.ItemKind.Join && i.Segment.Caps == Capitals.None))
        {
            // Every reader sees the same text: one pass over the joined runs.
            var visible = new StringBuilder();
            var code = new StringBuilder();
            var starts = new int[segs.Length];
            for (int i = 0; i < segs.Length; i++)
            {
                StringBuilder sb = segs[i].Code ? code : visible;
                starts[i] = sb.Length;
                sb.Append(segs[i].Text);
            }

            Stream(segs, starts, visible.ToString(), false, replacement);
            Stream(segs, starts, code.ToString(), true, replacement);
        }
        else
        {
            Readings(flow, false, replacement);
            Readings(flow, true, replacement);
        }

        for (int i = 0; i < segs.Length; i++)
        {
            if (replacement[i] is { } text)
            {
                _changed.Add(SetLeafText(segs[i].Leaf, segs[i].Prefix + (segs[i].Escaped ? EncodedText.EncodeX(text) : text)));
            }
        }
    }

    // Removes every character a match covers in any reading. Each unbroken stretch inside one alternative gets its own mark, so every
    // reading shows a mark where it lost text.
    private void Readings(ReadingFlow flow, bool code, string?[] replacement)
    {
        ReadingMatcher.Coverage coverage = ReadingMatcher.Cover(flow, code, _ctx, _location, out string text, out int[] starts, out bool[] covered);
        if (coverage == ReadingMatcher.Coverage.Views)
        {
            _ctx.Report.MixturesNotTried(_location);
        }
        else if (coverage == ReadingMatcher.Coverage.Partial)
        {
            _ctx.Report.Unchecked("redaction.readings-unchecked", _location, "Tracked changes, hidden or alternate text give a paragraph more readings than can be tried; remove them first.");
        }

        var edge = new bool[flow.Items.Count + 1];
        foreach (ReadingFlow.Group g in flow.Groups)
        {
            edge[g.From] = true;
            edge[g.To] = true;
        }

        // The start of the run of covered characters each position belongs to.
        var run = new int[text.Length];
        var length = new int[text.Length];
        int first = -1;
        bool cut = false;
        for (int i = 0; i < flow.Items.Count; i++)
        {
            cut |= edge[i] || flow.Items[i].Kind != ReadingFlow.ItemKind.Text;
            for (int k = starts[i]; k < starts[i + 1]; k++)
            {
                if (!covered[k] || flow.Items[i].Kind != ReadingFlow.ItemKind.Text)
                {
                    first = -1;
                    continue;
                }

                if (first < 0 || cut)
                {
                    // A mark is written into a run, so a stretch does not start at a tab or break.
                    if (flow.Items[i].Segment.Leaf.IsNull)
                    {
                        first = -1;
                        continue;
                    }

                    first = k;
                }

                cut = false;
                run[k] = first;
                length[first] = k - first + 1;
            }
        }

        for (int i = 0, segment = 0; i < flow.Items.Count; i++)
        {
            ReadingFlow.Item item = flow.Items[i];
            if (item.Kind != ReadingFlow.ItemKind.Text)
            {
                continue;
            }

            int s = segment++;
            if (item.Segment.Code != code || item.Segment.Leaf.IsNull)
            {
                continue; // a tab or break inside a match stays where it is
            }

            string t = item.Segment.Stored ?? item.Segment.Text;
            var sb = new StringBuilder(t.Length);
            bool changed = false;
            for (int j = 0; j < t.Length; j++)
            {
                int g = starts[i] + j;
                if (!covered[g])
                {
                    sb.Append(t[j]);
                    continue;
                }

                changed = true;
                if (run[g] == g)
                {
                    sb.Append(_ctx.Mark(text.Substring(g, length[g]), code));
                    _count++;
                }
            }

            if (changed)
            {
                replacement[s] = sb.ToString();
            }
        }
    }

    private void Stream(TextSegment[] segs, int[] starts, string text, bool code, string?[] replacement)
    {
        if (text.Length == 0 || !_ctx.FindSpans(text, _location, _spans))
        {
            return;
        }

        var covered = new int[text.Length]; // 0 not covered, 1 covered, 2 first char of a span
        var spans = _spans.ToArray();
        foreach ((int s, int l) in spans)
        {
            for (int k = s; k < s + l; k++)
            {
                covered[k] = 1;
            }
        }

        int spanIndex = 0;
        bool placed = false;
        for (int i = 0; i < segs.Length; i++)
        {
            if (segs[i].Code != code)
            {
                continue;
            }

            string t = segs[i].Stored ?? segs[i].Text;
            var sb = new StringBuilder(t.Length);
            bool changed = false;
            for (int j = 0; j < t.Length; j++)
            {
                int g = starts[i] + j;
                while (spanIndex < spans.Length - 1 && g >= spans[spanIndex].Start + spans[spanIndex].Length)
                {
                    spanIndex++;
                    placed = false;
                }

                if (covered[g] == 0)
                {
                    sb.Append(t[j]);
                    continue;
                }

                if (segs[i].Leaf.IsNull)
                {
                    sb.Append(t[j]); // a tab or break inside a match stays where it is
                    continue;
                }

                changed = true;
                if (!placed)
                {
                    (int s, int l) = spans[spanIndex];
                    sb.Append(_ctx.Mark(text.Substring(s, l), code));
                    placed = true;
                    _count++;
                }
            }

            if (changed)
            {
                replacement[i] = sb.ToString();
            }
        }

    }

    // A slide field (ECMA-376 Part 1 §21.1.2.2.4) is filled in again by the application; where it lost text it becomes a run.
    private void UnlinkSlideFields()
    {
        foreach (MarkupNode leaf in _changed)
        {
            MarkupNode field = leaf.Parent;
            if (field.IsNull || field.LocalNameString != "fld" || Ns.Classify(field.NamespaceUriBytes) != NsKind.Dml)
            {
                continue;
            }

            string prefix = PrefixOf(field);
            var run = new StringBuilder("<" + prefix + "r>");
            for (MarkupNode c = field.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element && c.LocalNameString != "pPr")
                {
                    run.Append(c.OuterXml);
                }
            }

            run.Append("</" + prefix + "r>");
            field.ReplaceWithXml(Encoding.UTF8.GetBytes(run.ToString()));
            _ctx.Report.Add("field-unlinked", _location, 1);
        }
    }

    // The other branches of alternate content whose text changed: a picture there still shows the old content.
    private void FallbackPictures(MarkupNode document)
    {
        foreach (MarkupNode alternate in RedactionSupport.Descendants(document).Where(MarkupCompatibility.IsAlternateContent).ToArray())
        {
            if (!_changed.Any(leaf => IsUnder(leaf, alternate)))
            {
                continue;
            }

            for (MarkupNode branch = alternate.FirstChild; !branch.IsNull; branch = branch.NextSibling)
            {
                if (branch.Kind == MarkupNodeKind.Element && !_changed.Any(leaf => IsUnder(leaf, branch)))
                {
                    StalePreviews.AddRange(PackageRedactor.PictureIds(branch));
                }
            }
        }
    }

    private static bool IsUnder(MarkupNode node, MarkupNode ancestor)
    {
        for (MarkupNode n = node; !n.IsNull; n = n.Parent)
        {
            if (n == ancestor)
            {
                return true;
            }
        }

        return false;
    }

    // Returns the node that shows the change.
    private static MarkupNode SetLeafText(MarkupNode leaf, string text)
    {
        if (leaf.Kind == MarkupNodeKind.Element && leaf.LocalNameString is "sym" or "symEx")
        {
            // The character was in attributes: what is left of it is ordinary text, or nothing.
            MarkupNode run = leaf.Parent;
            if (text.Length > 0)
            {
                string word = run.LocalNameString == "r" ? PrefixOf(run) : "w:";
                leaf.ReplaceWithXml(Encoding.UTF8.GetBytes("<" + word + "t>" + SecurityElement.Escape(text) + "</" + word + "t>"));
            }
            else
            {
                leaf.Remove();
            }

            return run;
        }

        if (leaf.Kind == MarkupNodeKind.Element && leaf.LocalNameString is "begChr" or "sepChr" or "endChr" or "chr" && Ns.Classify(leaf.NamespaceUriBytes) == NsKind.Math)
        {
            // One character, or none.
            leaf.SetAttribute(PrefixOf(leaf) + "val", text.Length > 0 ? text[..(char.IsHighSurrogate(text[0]) && text.Length > 1 ? 2 : 1)] : string.Empty);
            return leaf;
        }

        leaf.SetText(text);
        if (leaf.Kind != MarkupNodeKind.Element)
        {
            return leaf;
        }

        bool padded = text.Length > 0 && (text[0] == ' ' || text[^1] == ' ');
        if (padded && Ns.Classify(leaf.NamespaceUriBytes) != NsKind.Dml && RedactionSupport.Attr(leaf, "space") is null)
        {
            leaf.SetAttribute("xml:space", "preserve");
        }

        return leaf;
    }

    private void Generic(MarkupNode parent)
    {
        for (MarkupNode c = parent.FirstChild; !c.IsNull;)
        {
            MarkupNode next = c.NextSibling;
            switch (c.Kind)
            {
                case MarkupNodeKind.Element:
                    Element(c);
                    break;
                case MarkupNodeKind.Text:
                case MarkupNodeKind.CData:
                    if (!_handled.Contains(parent) && !_handled.Contains(c))
                    {
                        TextNode(c, parent);
                    }

                    break;
                case MarkupNodeKind.Comment:
                case MarkupNodeKind.ProcessingInstruction:
                    if (_ctx.FindSpans(Encoding.UTF8.GetString(c.RawContent), _location, _spans))
                    {
                        c.Remove();
                        _count++;
                    }

                    break;
            }

            c = next;
        }
    }

    private void Element(MarkupNode el)
    {
        Nesting.Check();
        Attributes(el);
        if (ShownValues.IsChartCache(el))
        {
            _chartCodes ??= ShownValues.ChartCodes(el.Document!.Root);
            foreach ((MarkupNode point, string _) in ShownValues.ChartPoints(el, _chartCodes, _ctx.Matches))
            {
                point.Remove();
                _count++;
            }
        }

        if (OoxmlText.IsSml(el, "c") || OoxmlText.IsSml(el, "cell"))
        {
            Cell(el);
        }

        TypedText typed = FormatValues.TypeOfText(el);
        if (typed != TypedText.None && MightHold(el.InnerText) && !FormatValues.IsText(el, el.InnerText))
        {
            if (_ctx.Apply(el.InnerText, false, _location, out string cut) > 0)
            {
                _count++;
                if (typed == TypedText.Property)
                {
                    el.Remove();
                }
                else
                {
                    string p = PrefixOf(el);
                    el.ReplaceWithXml(Encoding.UTF8.GetBytes($"<{p}lpwstr>{SecurityElement.Escape(cut)}</{p}lpwstr>"));
                }

                return;
            }
        }

        Generic(el);
    }

    private static string PrefixOf(MarkupNode el) => el.Prefix.Length == 0 ? string.Empty : Encoding.UTF8.GetString(el.Prefix) + ":";

    // Whether the value can hold a match at all, as written, as base64 or with its escapes read: asked before the costlier questions.
    private bool MightHold(string value) => value.Length > 0
        && (_ctx.Touches(value, _location)
            || value.Contains("_x", StringComparison.Ordinal) && _ctx.Touches(EncodedText.DecodeX(value), _location)
            || EncodedText.TryDecodeBase64(value, out _));

    private void Attributes(MarkupNode el)
    {
        List<(string Name, string? Value)>? edits = null;
        foreach (MarkupAttributeRef a in el.Attributes)
        {
            if (a.IsNamespaceDeclaration)
            {
                continue;
            }

            NsKind kind = Ns.Classify(a.NamespaceUriBytes);
            if (kind is NsKind.Rel or NsKind.Mc)
            {
                continue;
            }

            string name = Encoding.UTF8.GetString(a.RawName);
            if (name == "xml:space")
            {
                continue;
            }

            string value = a.Value;
            if (!MightHold(value) || FormatValues.IsAttribute(el, a, value))
            {
                continue;
            }

            // A number format is a small language; with a part taken out it is not one. The values show unformatted instead.
            if (name == "formatCode" && IsFormatPlace(el))
            {
                if (_ctx.Apply(value, false, _location, out _) > 0)
                {
                    (edits ??= []).Add((name, "General"));
                    _count++;
                }

                continue;
            }

            // A calculated field of a pivot table, and a link to a place in the workbook, are formulas.
            if (name is "formula" or "location" && OoxmlText.IsSmlNode(el))
            {
                if (FormulaText.Redact(EncodedText.DecodeX(value), _ctx, _location, out string formula) > 0)
                {
                    (edits ??= []).Add((name, EncodedText.EncodeX(formula)));
                    _count++;
                }

                continue;
            }

            // A type name (xsi:type) with a part taken out names nothing; the attribute goes.
            if (a.LocalName.SequenceEqual("type"u8) && a.IsInNamespace("http://www.w3.org/2001/XMLSchema-instance"u8))
            {
                if (_ctx.Apply(value, false, _location, out _) > 0)
                {
                    (edits ??= []).Add((name, null));
                    _count++;
                }

                continue;
            }

            if (Base64(value, out string reencoded))
            {
                (edits ??= []).Add((name, reencoded));
                _count++;
                continue;
            }

            // A date that loses a part is no longer a date; the attributes that hold one are optional.
            if (FormatValues.IsDateTime(value))
            {
                if (_ctx.Apply(value, false, _location, out string cut) > 0 && !FormatValues.IsDateTime(cut))
                {
                    (edits ??= []).Add((name, null));
                    _count++;
                    continue;
                }
            }

            // SpreadsheetML names and captions use the same _xHHHH_ escapes as its strings.
            bool escaped = OoxmlText.IsSmlNode(el);
            string plain = escaped ? EncodedText.DecodeX(value) : value;
            if (_ctx.Apply(plain, IsIdentifierAttribute(el, a), _location, out string replaced) > 0)
            {
                (edits ??= []).Add((name, escaped ? EncodedText.EncodeX(replaced) : replaced));
                _count++;
            }
        }

        if (edits is not null)
        {
            foreach ((string name, string? value) in edits)
            {
                if (value is null)
                {
                    el.RemoveAttribute(name);
                }
                else
                {
                    el.SetAttribute(name, value);
                }
            }
        }
    }

    // A value that is wholly base64 is binary data held as text (a custom XML blob, an embedded file). Its bytes are searched for literal matches,
    // and for patterns when they read as text; a match is overwritten in the bytes, which keeps the length, and the value is encoded again.
    private bool Base64(string value, out string reencoded)
    {
        reencoded = value;
        if (!EncodedText.TryDecodeBase64(value, out byte[] bytes))
        {
            return false;
        }

        int n = BinaryText.Redact(bytes, _ctx, false, _location, patterns: EncodedText.LooksLikeText(bytes));
        if (n == 0)
        {
            return false;
        }

        reencoded = EncodedText.EncodeBase64Like(value, bytes);
        return true;
    }

    // SpreadsheetML and chart markup, where formatCode holds a number format.
    private static bool IsFormatPlace(MarkupNode el)
    {
        string space = Encoding.UTF8.GetString(el.NamespaceUriBytes);
        return OoxmlText.IsSmlNode(el) || space.Contains("spreadsheetml", StringComparison.Ordinal) || space.Contains("/chart", StringComparison.Ordinal);
    }

    // Names that other places refer to, or that have to differ from each other: each removed text gets a mark of its own, the
    // same wherever it is taken.
    private static bool IsIdentifierAttribute(MarkupNode el, MarkupAttributeRef a)
    {
        string attr = Encoding.UTF8.GetString(a.LocalName);
        string element = el.LocalNameString;
        if (attr == "anchor")
        {
            return element == "hyperlink";
        }

        // SpreadsheetML and its extensions, and the slicers drawn on a sheet.
        string space = Encoding.UTF8.GetString(el.NamespaceUriBytes);
        if (!OoxmlText.IsSmlNode(el) && !space.Contains("spreadsheetml", StringComparison.Ordinal) && !space.Contains("slicer", StringComparison.Ordinal))
        {
            return attr == "name" && element == "bookmarkStart";
        }

        // Everything a pivot table stores by name: field and item names, calculated formulas.
        MarkupNode root = el.Document!.Root;
        if (root.LocalNameString.StartsWith("pivot", StringComparison.Ordinal) && attr is "name" or "v")
        {
            return true;
        }

        return (element, attr) switch
        {
            ("definedName" or "sheet" or "table" or "tableColumn" or "cellStyle" or "queryTableField" or "slicer", "name") => true,
            ("slicerCacheDefinition" or "timelineCacheDefinition" or "timeline", "name") => true,
            ("table", "displayName") => true,
            ("worksheetSource", "name" or "sheet") => true,
            ("slicerCacheDefinition" or "timelineCacheDefinition", "sourceName") => true,
            ("slicer" or "timeline", "cache") => true,
            ("pivotTable", "name") => true,
            ("hyperlink", "location") => true,
            _ => false,
        };
    }

    private static bool IsIdentifierText(MarkupNode parent)
    {
        ReadOnlySpan<byte> n = parent.LocalName;
        return n.SequenceEqual("f"u8) || n.SequenceEqual("formula"u8) || n.SequenceEqual("formula1"u8) || n.SequenceEqual("formula2"u8)
            || n.SequenceEqual("definedName"u8) || n.SequenceEqual("instrText"u8) || n.SequenceEqual("delInstrText"u8)
            // ECMA-376 Part 1 §21.2.2.149: the pivot table a chart is drawn from.
            || n.SequenceEqual("name"u8) && parent.Parent.LocalNameString == "pivotSource";
    }

    private void TextNode(MarkupNode node, MarkupNode parent)
    {
        string text = node.Kind == MarkupNodeKind.CData ? Encoding.UTF8.GetString(node.RawContent) : node.InnerText;
        if (MightHold(text) && FormatValues.IsText(parent, text))
        {
            return;
        }

        string result;
        if (Base64(text, out string reencoded))
        {
            result = reencoded;
        }
        else
        {
            bool escaped = OoxmlText.IsSmlNode(parent);
            string plain = escaped ? EncodedText.DecodeX(text) : text;
            string replaced;
            bool format = parent.LocalNameString == "formatCode" && IsFormatPlace(parent);
            bool unchanged = ReadingCheck.IsHeaderOrFooter(parent) ? !HeaderText(plain, out replaced)
                : FormatValues.IsFormula(parent) ? FormulaText.Redact(plain, _ctx, _location, out replaced) == 0
                : _ctx.Apply(plain, IsIdentifierText(parent), _location, out replaced) == 0;
            if (format && !unchanged)
            {
                replaced = "General";
            }

            if (unchanged)
            {
                return;
            }

            result = escaped ? EncodedText.EncodeX(replaced) : replaced;
        }

        _count++;
        if (node.Kind == MarkupNodeKind.Text)
        {
            node.SetText(result);
        }
        else
        {
            parent.SetText(result);
        }
    }

    // A header or footer string is matched as written and also as shown: ECMA-376 Part 1 §18.3.1.46 puts formatting codes (& and what follows) inside it.
    private bool HeaderText(string raw, out string result)
    {
        var shown = new StringBuilder(raw.Length);
        var places = new List<int>(raw.Length);
        for (int i = 0; i < raw.Length; i++)
        {
            if (raw[i] == '&' && i + 1 < raw.Length)
            {
                char code = raw[++i];
                if (code == '"')
                {
                    int close = raw.IndexOf('"', i + 1);
                    i = close < 0 ? raw.Length : close;
                }
                else if (char.IsAsciiDigit(code))
                {
                    while (i + 1 < raw.Length && char.IsAsciiDigit(raw[i + 1]))
                    {
                        i++;
                    }
                }
                else if (code == 'K')
                {
                    i += 6;
                }
                else if (code is '&' or 'L' or 'C' or 'R')
                {
                    shown.Append(code == '&' ? '&' : '\n');
                    places.Add(i);
                }

                continue;
            }

            shown.Append(raw[i]);
            places.Add(i);
        }

        var covered = new bool[raw.Length];
        var spans = new List<(int Start, int Length)>();
        _ctx.FindSpans(raw, _location, spans);
        foreach ((int s, int l) in spans)
        {
            covered.AsSpan(s, l).Fill(true);
        }

        _ctx.FindSpans(shown.ToString(), _location, spans);
        foreach ((int s, int l) in spans)
        {
            for (int k = s; k < s + l; k++)
            {
                covered[places[k]] = true;
            }
        }

        var sb = new StringBuilder(raw.Length);
        bool changed = false;
        for (int i = 0; i < raw.Length;)
        {
            if (!covered[i])
            {
                sb.Append(raw[i++]);
                continue;
            }

            int end = i;
            while (end < raw.Length && covered[end])
            {
                end++;
            }

            sb.Append(_ctx.Mark(raw[i..end], false));
            changed = true;
            i = end;
        }

        result = sb.ToString();
        return changed;
    }

    // SpreadsheetML cells: a matched number or formula result becomes a string; shared-string cells are handled with the string table.
    private void Cell(MarkupNode cell)
    {
        MarkupNode v = default;
        bool hasFormula = false;
        for (MarkupNode c = cell.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            if (OoxmlText.IsSml(c, "v"))
            {
                v = c;
            }
            else if (OoxmlText.IsSml(c, "f"))
            {
                hasFormula = true;
            }
        }

        if (v.IsNull)
        {
            return;
        }

        _handled.Add(v);
        string? t = cell.GetAttribute("t");
        if (t is "s" or "e")
        {
            return;
        }

        // A string result is stored with the same _xHHHH_ escapes as a string item.
        bool textResult = t is "str" or "inlineStr";
        string value = textResult ? EncodedText.DecodeX(v.InnerText) : v.InnerText;
        if (_ctx.Apply(value, false, _location, out string replaced) == 0)
        {
            return;
        }

        if (textResult)
        {
            replaced = EncodedText.EncodeX(replaced);
        }

        _count++;
        bool external = OoxmlText.IsSml(cell, "cell");
        if (hasFormula || external)
        {
            cell.SetAttribute("t", "str");
            v.SetText(replaced);
            return;
        }

        v.Remove();
        cell.SetAttribute("t", "inlineStr");
        string p = PrefixOf(cell);
        string space = replaced.StartsWith(' ') || replaced.EndsWith(' ') ? " xml:space=\"preserve\"" : string.Empty;
        cell.AppendXml(Encoding.UTF8.GetBytes($"<{p}is><{p}t{space}>{SecurityElement.Escape(replaced)}</{p}t></{p}is>"));
    }
}
