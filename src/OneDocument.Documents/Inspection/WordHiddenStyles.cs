using System.Linq;
using RecursiveAI.OneDocument.Documents.Styles;
using RecursiveAI.OneDocument.Inspection;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Schema;

namespace RecursiveAI.OneDocument.Documents.Inspection;

/// <summary>
/// Decides whether the styles of a document hide a run that says nothing about it itself (ECMA-376 Part 1 §17.7.2 style hierarchy,
/// §17.7.3 toggle properties, §17.7.6 table style regions, §17.3.2.41 vanish). One instance holds one styles part.
/// </summary>
internal sealed class WordHiddenStyles
{
    private const int MaxChain = 64;

    private sealed class Style
    {
        public string Type = "paragraph";
        public string? BasedOn;
        public string? Link;
        public bool? Vanish;
        public long? RowBand;
        public long? ColumnBand;
        public readonly Dictionary<string, bool> Regions = new(StringComparer.Ordinal);
    }

    // Where each row of a table and each cell of a row stands, worked out once per table so that long tables stay linear.
    private sealed record Table(Dictionary<MarkupNode, int> Rows, Dictionary<MarkupNode, Dictionary<MarkupNode, int>> Cells);

    private readonly Dictionary<string, Style> _styles = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _defaults = new(StringComparer.Ordinal);
    private readonly Dictionary<MarkupNode, Table> _tables = [];
    private bool _defaultVanish;

    /// <summary>Gets a value indicating whether any setting in the styles part hides text; when none does, no run needs resolving.</summary>
    internal bool CanHide { get; private set; }

    internal WordHiddenStyles(MarkupDocument? styles)
    {
        if (styles is null)
        {
            return;
        }

        foreach (MarkupNode e in InspectionXml.Children(styles.Root))
        {
            if (e.LocalName.SequenceEqual("docDefaults"u8))
            {
                _defaultVanish = Vanish(Child(Child(e, "rPrDefault"u8), "rPr"u8)) == true;
                CanHide |= _defaultVanish;
                continue;
            }

            if (!e.LocalName.SequenceEqual("style"u8) || InspectionXml.Attr(e, "styleId"u8) is not { } id)
            {
                continue;
            }

            var style = new Style { Type = InspectionXml.Attr(e, "type"u8) ?? "paragraph" };
            foreach (MarkupNode c in InspectionXml.Children(e))
            {
                ReadOnlySpan<byte> n = c.LocalName;
                if (n.SequenceEqual("basedOn"u8))
                {
                    style.BasedOn = InspectionXml.Attr(c, "val"u8);
                }
                else if (n.SequenceEqual("link"u8))
                {
                    style.Link = InspectionXml.Attr(c, "val"u8);
                }
                else if (n.SequenceEqual("rPr"u8))
                {
                    style.Vanish = Vanish(c);
                }
                else if (n.SequenceEqual("tblPr"u8))
                {
                    style.RowBand = Number(Child(c, "tblStyleRowBandSize"u8));
                    style.ColumnBand = Number(Child(c, "tblStyleColBandSize"u8));
                }
                else if (n.SequenceEqual("tblStylePr"u8) && InspectionXml.Attr(c, "type"u8) is { } region && Vanish(Child(c, "rPr"u8)) is { } v)
                {
                    style.Regions[region] = v;
                    CanHide |= v;
                }
            }

            CanHide |= style.Vanish == true;
            _styles.TryAdd(id, style);
            if (InspectionXml.Attr(e, "default"u8) is "1" or "true" or "on")
            {
                _defaults.TryAdd(style.Type, id);
            }
        }
    }

    /// <summary>Tells what the styles make of a run that has no vanish setting of its own.</summary>
    internal bool Hides(MarkupNode run)
    {
        MarkupNode paragraph = InspectionXml.Ancestor(run, "p"u8);
        bool? table = paragraph.IsNull ? null : TableVanish(paragraph);
        bool? para = paragraph.IsNull ? null : Chain(Resolve(StyleName(Child(paragraph, "pPr"u8), "pStyle"u8), "paragraph"));
        bool? character = Chain(Resolve(StyleName(RunProperties(run), "rStyle"u8), "character"));

        // §17.7.3: vanish is a toggle, so the levels that set it combine by exclusive or; with none, the document default stands.
        if (table is null && para is null && character is null)
        {
            return _defaultVanish;
        }

        return (table == true) ^ (para == true) ^ (character == true);
    }

    /// <summary>Tells whether a numbering level's own formatting hides the number it writes; <paramref name="level"/> is a <c>w:lvl</c>.</summary>
    internal bool HidesNumber(MarkupNode level)
    {
        MarkupNode rPr = Child(level, "rPr"u8);
        if (Vanish(rPr) is { } direct)
        {
            return direct;
        }

        bool? character = Chain(Resolve(StyleName(rPr, "rStyle"u8), "character", fallBack: false));
        bool? para = Chain(Resolve(StyleName(level, "pStyle"u8), "paragraph", fallBack: false));
        return character is null && para is null ? _defaultVanish : (character == true) ^ (para == true);
    }

    // The style a reference means. A reference to a style of the other type is followed to its linked style (§17.7.4.6 link); a
    // missing or unusable reference falls back to the default style of the type (§17.7.4.9).
    private string? Resolve(string? id, string type, bool fallBack = true)
    {
        if (id is not null && _styles.TryGetValue(id, out Style? style))
        {
            if (style.Type == type)
            {
                return id;
            }

            if (style.Link is { } link && _styles.TryGetValue(link, out Style? linked) && linked.Type == type)
            {
                return link;
            }
        }

        return fallBack ? _defaults.GetValueOrDefault(type) : null;
    }

    private IEnumerable<Style> Lineage(string? id)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (id is not null && seen.Count < MaxChain && seen.Add(id) && _styles.TryGetValue(id, out Style? style))
        {
            yield return style;
            id = style.BasedOn;
        }
    }

    // The nearest setting on a style or the styles it is based on; null when none sets it.
    private bool? Chain(string? id)
    {
        foreach (Style s in Lineage(id))
        {
            if (s.Vanish is { } v)
            {
                return v;
            }
        }

        return null;
    }

    private bool? TableVanish(MarkupNode paragraph)
    {
        MarkupNode cell = default;
        MarkupNode row = default;
        MarkupNode table = default;
        for (MarkupNode n = paragraph.Parent; !n.IsNull && n.Kind == MarkupNodeKind.Element; n = n.Parent)
        {
            if (cell.IsNull && n.LocalName.SequenceEqual("txbxContent"u8))
            {
                return null; // a text box inside a cell is a story of its own
            }

            if (cell.IsNull && n.LocalName.SequenceEqual("tc"u8))
            {
                cell = n;
            }
            else if (!cell.IsNull && row.IsNull && n.LocalName.SequenceEqual("tr"u8))
            {
                row = n;
            }
            else if (!row.IsNull && n.LocalName.SequenceEqual("tbl"u8))
            {
                table = n;
                break;
            }
        }

        if (table.IsNull)
        {
            return null;
        }

        MarkupNode tblPr = Child(table, "tblPr"u8);
        string? styleId = Resolve(StyleName(tblPr, "tblStyle"u8), "table");
        List<Style> lineage = [.. Lineage(styleId)];
        if (lineage.Count == 0)
        {
            return null;
        }

        if (!_tables.TryGetValue(table, out Table? t))
        {
            t = new Table(Positions(Collect(table, "tr"u8)), []);
            _tables.Add(table, t);
        }

        if (!t.Cells.TryGetValue(row, out Dictionary<MarkupNode, int>? cells))
        {
            cells = Positions(Collect(row, "tc"u8));
            t.Cells.Add(row, cells);
        }

        MarkupNode look = Child(Child(row, "tblPrEx"u8), "tblLook"u8);
        if (look.IsNull)
        {
            look = Child(tblPr, "tblLook"u8);
        }

        long rowBand = Number(Child(tblPr, "tblStyleRowBandSize"u8)) ?? lineage.Select(s => s.RowBand).FirstOrDefault(v => v is not null) ?? 1;
        long columnBand = Number(Child(tblPr, "tblStyleColBandSize"u8)) ?? lineage.Select(s => s.ColumnBand).FirstOrDefault(v => v is not null) ?? 1;

        bool? result = Chain(styleId);
        foreach (string region in StyleSheet.TableRegionsOf(
            StyleSheet.ReadLook(look.IsNull ? default : new MarkupRef(look.Parent)),
            t.Rows.GetValueOrDefault(row), t.Rows.Count, cells.GetValueOrDefault(cell), cells.Count, Math.Max(1, rowBand), Math.Max(1, columnBand)))
        {
            foreach (Style s in lineage)
            {
                if (s.Regions.TryGetValue(region, out bool v))
                {
                    result = v;
                    break;
                }
            }
        }

        return result;
    }

    private static Dictionary<MarkupNode, int> Positions(List<MarkupNode> nodes)
    {
        var positions = new Dictionary<MarkupNode, int>(nodes.Count);
        for (int i = 0; i < nodes.Count; i++)
        {
            positions[nodes[i]] = i;
        }

        return positions;
    }

    // The rows of a table, or the cells of a row, including those inside content controls and other wrappers.
    private static List<MarkupNode> Collect(MarkupNode parent, ReadOnlySpan<byte> name)
    {
        var found = new List<MarkupNode>();
        var stack = new Stack<MarkupNode>();
        Push(parent);
        while (stack.Count > 0)
        {
            MarkupNode n = stack.Pop();
            if (n.LocalName.SequenceEqual(name))
            {
                found.Add(n);
            }
            else if (!n.LocalName.SequenceEqual("tbl"u8) && !n.LocalName.SequenceEqual("tc"u8) && !n.LocalName.SequenceEqual("tr"u8))
            {
                Push(n);
            }
        }

        return found;

        void Push(MarkupNode n)
        {
            List<MarkupNode> children = InspectionXml.Children(n);
            for (int i = children.Count - 1; i >= 0; i--)
            {
                stack.Push(children[i]);
            }
        }
    }

    internal static MarkupNode Child(MarkupNode node, ReadOnlySpan<byte> local)
    {
        if (!node.IsNull)
        {
            foreach (MarkupNode c in node.ChildElements)
            {
                if (c.LocalName.SequenceEqual(local))
                {
                    return c;
                }
            }
        }

        return default;
    }

    // A run's w:rPr. A math run has its own m:rPr before it, which holds none of the text formatting.
    internal static MarkupNode RunProperties(MarkupNode run)
    {
        foreach (MarkupNode c in run.ChildElements)
        {
            if (c.LocalName.SequenceEqual("rPr"u8) && c.NamespaceUriBytes.IndexOf("wordprocessingml"u8) >= 0)
            {
                return c;
            }
        }

        return default;
    }

    // The vanish or specVanish setting of run properties; null when they set neither.
    internal static bool? Vanish(MarkupNode rPr)
    {
        bool? result = null;
        if (!rPr.IsNull)
        {
            foreach (MarkupNode c in rPr.ChildElements)
            {
                if (c.LocalName.SequenceEqual("vanish"u8) || c.LocalName.SequenceEqual("specVanish"u8))
                {
                    result = result == true || InspectionXml.Attr(c, "val"u8) is null or "1" or "true" or "on";
                }
            }
        }

        return result;
    }

    private static string? StyleName(MarkupNode properties, ReadOnlySpan<byte> name)
    {
        MarkupNode e = Child(properties, name);
        return e.IsNull ? null : InspectionXml.Attr(e, "val"u8);
    }

    private static long? Number(MarkupNode e) =>
        !e.IsNull && long.TryParse(InspectionXml.Attr(e, "val"u8), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out long v) && v > 0 ? v : null;
}
