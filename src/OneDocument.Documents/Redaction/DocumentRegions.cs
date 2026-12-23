using System.Globalization;
using System.Linq;
using System.Security;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// Paragraph regions of a word-processing document. A removed paragraph keeps its properties and gets one run holding the mark; what
// hung off it (comments, notes, pictures, embedded objects, hyperlink targets) goes with it. Constructs that start in one paragraph and end
// in another (fields, bookmarks, comment and permission ranges, tracked moves) stay whole.
internal static partial class DocumentRegions
{
    public static void Apply(OpcPackage package, RedactionPlan plan, RedactionReport report, OfficeLimits limits)
    {
        var ranges = new List<ParagraphRegion>();
        foreach (RedactionRegion region in plan.Regions)
        {
            if (region is ParagraphRegion p)
            {
                ranges.Add(p);
            }
            else
            {
                report.Gap("redaction.region-not-applicable", region.GetType().Name, "Only paragraph regions apply to a word-processing document.");
            }
        }

        if (ranges.Count == 0)
        {
            return;
        }

        string? main = RedactionSupport.MainPart(package);
        MarkupDocument? doc = main is null ? null : RedactionSupport.Load(package, main, limits);
        if (main is null || doc is null || doc.Root.IsNull)
        {
            report.Gap("redaction.region-failed", "/", "The main document part could not be read.");
            return;
        }

        var ctx = new RedactionContext(plan, report, limits);
        string mark = ctx.RegionMark();
        HashSet<string> before = RedactionSupport.Reachable(package);

        MarkupNode body = RedactionSupport.ChildrenNamed(doc.Root, "body").FirstOrDefault();
        if (body.IsNull)
        {
            report.Gap("redaction.region-failed", main, "The document has no body.");
            return;
        }

        List<MarkupNode> paragraphs = RedactionSupport.Descendants(body).Where(IsParagraph).ToList();
        var selected = new HashSet<MarkupNode>();
        foreach (ParagraphRegion r in ranges)
        {
            if (r.Last >= paragraphs.Count)
            {
                report.Gap("redaction.region-failed", main, FormattableString.Invariant($"Paragraphs {r.First} to {r.Last} were asked for; the document has {paragraphs.Count}, counted from zero."));
            }

            for (int i = r.First; i <= r.Last && i < paragraphs.Count; i++)
            {
                // A paragraph of a text box inside a removed paragraph is removed with it.
                selected.Add(paragraphs[i]);
                selected.UnionWith(RedactionSupport.Descendants(paragraphs[i]).Where(IsParagraph));
            }
        }

        if (selected.Count == 0)
        {
            return;
        }

        AddTwins(selected);
        var holdsContent = new HashSet<MarkupNode>(selected.Where(HoldsContent));
        var removedText = new List<string>(selected.Select(Text).Where(static t => t.Length > 0));

        int fields = UnlinkCrossingFields(body, selected);
        report.Add("region-field", main, fields);
        report.Add("region-move", main, EmptyMoveCounterparts(body, selected));
        List<Binding> bindings = ContentControls(package, main, body, selected, report, limits);
        TableCaptions(body, selected, report, main);
        HashSet<(string, string)> keptRanges = CrossingRanges(body, selected);

        var known = new HashSet<string>(package.GetRelationships(main).Select(static r => r.Id), StringComparer.Ordinal);
        var usedRelationships = new HashSet<string>(StringComparer.Ordinal);
        var diagramDrawings = new HashSet<string>(StringComparer.Ordinal);
        bool diagrams = false;
        var comments = new HashSet<string>(StringComparer.Ordinal);
        var footnotes = new HashSet<string>(StringComparer.Ordinal);
        var endnotes = new HashSet<string>(StringComparer.Ordinal);

        // Listed before any is blanked: a paragraph of a text box loses its place in the tree with the paragraph around it.
        foreach (MarkupNode p in paragraphs.Where(p => selected.Contains(p) && !HasAncestor(p, selected)).ToList())
        {
            usedRelationships.UnionWith(RedactionSupport.RelationshipIdsUsed(p, known));
            diagramDrawings.UnionWith(RegionRemoval.DiagramDrawings(package, main, p, limits, out bool diagram));
            diagrams |= diagram;
            foreach (MarkupNode e in RedactionSupport.Descendants(p))
            {
                string local = e.LocalNameString;
                string? id = RedactionSupport.Attr(e, "id");
                if (id is null)
                {
                    continue;
                }

                if (local is "commentRangeStart" or "commentRangeEnd" or "commentReference")
                {
                    comments.Add(id);
                }
                else if (local == "footnoteReference")
                {
                    footnotes.Add(id);
                }
                else if (local == "endnoteReference")
                {
                    endnotes.Add(id);
                }
            }

            Blank(p, mark, keptRanges);
        }

        RedactionSupport.DropUnusedRelationships(package, main, doc, usedRelationships);
        if (diagrams)
        {
            RegionRemoval.DropDiagramDrawings(package, main, doc, diagramDrawings, report, limits);
        }

        RedactionSupport.Save(package, main, doc);
        foreach (ParagraphRegion r in ranges)
        {
            int count = Enumerable.Range(r.First, Math.Max(0, Math.Min(r.Last, paragraphs.Count - 1) - r.First + 1)).Count(i => holdsContent.Contains(paragraphs[i]));
            if (count == 0)
            {
                report.Gap("redaction.region-failed", main, FormattableString.Invariant($"Paragraphs {r.First} to {r.Last} hold nothing, so nothing was removed."));
            }
            else
            {
                report.Add("region", FormattableString.Invariant($"{main}!paragraphs {r.First}-{Math.Min(r.Last, paragraphs.Count - 1)}"), count);
            }
        }

        BlankStory(package, main, "/comments", "comment", comments, mark, limits, report);
        BlankStory(package, main, "/footnotes", "footnote", footnotes, mark, limits, report);
        BlankStory(package, main, "/endnotes", "endnote", endnotes, mark, limits, report);
        BoundData(package, main, bindings, report, limits);
        StyleReferences(package, main, removedText, report, limits);
        RegionRemoval.DerivedTitles(package, removedText, report, limits);
        _ = RedactionSupport.RemoveNewlyUnreachable(package, before, report);
    }

    private static bool IsParagraph(MarkupNode e) => RedactionSupport.Is(e, NsKind.Wml, "p");

    private static bool HasAncestor(MarkupNode node, HashSet<MarkupNode> set)
    {
        for (MarkupNode n = node.Parent; !n.IsNull; n = n.Parent)
        {
            if (set.Contains(n))
            {
                return true;
            }
        }

        return false;
    }

    private static string Text(MarkupNode paragraph) =>
        string.Concat(RedactionSupport.Descendants(paragraph).Where(static e => e.LocalNameString is "t" or "delText").Select(static t => t.InnerText));

    private static bool HoldsContent(MarkupNode paragraph) => RedactionSupport.Descendants(paragraph).Any(static e =>
        (RedactionSupport.Is(e.Parent, NsKind.Wml, "r") && e.LocalNameString != "rPr")
        || e.LocalNameString == "fldSimple" || RedactionSupport.Is(e, NsKind.Math, "t"));

    // ECMA-376 Part 3: the branches of an AlternateContent hold the same content drawn two ways (a text box and its fallback), so a
    // paragraph removed from one is removed from the others.
    private static void AddTwins(HashSet<MarkupNode> selected)
    {
        var pending = new Queue<MarkupNode>(selected);
        while (pending.Count > 0)
        {
            MarkupNode p = pending.Dequeue();
            for (MarkupNode branch = p; !branch.Parent.IsNull; branch = branch.Parent)
            {
                if (branch.Parent.LocalNameString != "AlternateContent")
                {
                    continue;
                }

                int ordinal = RedactionSupport.Descendants(branch).Where(IsParagraph).ToList().IndexOf(p);
                foreach (MarkupNode other in branch.Parent.ChildElements)
                {
                    if (other != branch && RedactionSupport.Descendants(other).Where(IsParagraph).Skip(ordinal).FirstOrDefault() is { IsNull: false } twin && ordinal >= 0 && selected.Add(twin))
                    {
                        pending.Enqueue(twin);
                    }
                }
            }
        }
    }

    // The nearest text box around a node, or the body: fields do not cross from one to another.
    private static MarkupNode Story(MarkupNode node, MarkupNode root)
    {
        for (MarkupNode n = node.Parent; !n.IsNull && n != root; n = n.Parent)
        {
            if (n.LocalNameString == "txbxContent")
            {
                return n;
            }
        }

        return root;
    }

    private static MarkupNode Paragraph(MarkupNode node)
    {
        MarkupNode n = node;
        while (!n.IsNull && !IsParagraph(n))
        {
            n = n.Parent;
        }

        return n;
    }

    private sealed class Field
    {
        public required MarkupNode Story { get; init; }

        public List<MarkupNode> Marks { get; } = [];

        public List<MarkupNode> Instruction { get; } = [];

        public List<MarkupNode> Result { get; } = [];

        public StringBuilder Code { get; } = new();

        public bool Separated { get; set; }

        public bool Closed { get; set; }
    }

    // ECMA-376 Part 1: a complex field is a begin, an instruction, a separator, a result and an end, in runs.
    private static List<Field> Fields(MarkupNode root)
    {
        var all = new List<Field>();
        var open = new Dictionary<MarkupNode, List<Field>>();
        foreach (MarkupNode e in RedactionSupport.Descendants(root))
        {
            if (!RedactionSupport.Is(e.Parent, NsKind.Wml, "r") || e.LocalNameString == "rPr")
            {
                continue;
            }

            MarkupNode story = Story(e, root);
            if (!open.TryGetValue(story, out List<Field>? stack))
            {
                open[story] = stack = [];
            }

            string? type = e.LocalNameString == "fldChar" ? RedactionSupport.Attr(e, "fldCharType") : null;
            Field? innermost = stack.Count > 0 ? stack[^1] : null;
            foreach (Field f in stack)
            {
                bool own = ReferenceEquals(f, innermost) && type is "separate" or "end";
                if (!own)
                {
                    (f.Separated ? f.Result : f.Instruction).Add(e);
                }
            }

            if (type == "begin")
            {
                var field = new Field { Story = story };
                field.Marks.Add(e);
                stack.Add(field);
                all.Add(field);
            }
            else if (innermost is not null && type == "separate")
            {
                innermost.Marks.Add(e);
                innermost.Separated = true;
            }
            else if (innermost is not null && type == "end")
            {
                innermost.Marks.Add(e);
                innermost.Closed = true;
                stack.RemoveAt(stack.Count - 1);
            }
            else if (innermost is { Separated: false } && e.LocalNameString is "instrText" or "delInstrText")
            {
                innermost.Code.Append(e.InnerText);
            }
        }

        return all;
    }

    // A field with a part inside the region and a part outside cannot keep its instruction or its ends: it is turned into the plain text
    // of the result that stays.
    private static int UnlinkCrossingFields(MarkupNode body, HashSet<MarkupNode> selected)
    {
        var stories = new Dictionary<MarkupNode, List<MarkupNode>>();
        var position = new Dictionary<MarkupNode, int>();
        foreach (MarkupNode p in RedactionSupport.Descendants(body).Where(IsParagraph))
        {
            MarkupNode story = Story(p, body);
            if (!stories.TryGetValue(story, out List<MarkupNode>? list))
            {
                stories[story] = list = [];
            }

            position[p] = list.Count;
            list.Add(p);
        }

        int n = 0;
        foreach (Field field in Fields(body).Where(static f => f.Closed))
        {
            MarkupNode first = Paragraph(field.Marks[0]);
            MarkupNode last = Paragraph(field.Marks[^1]);
            if (first.IsNull || last.IsNull)
            {
                continue;
            }

            bool inside = false;
            bool outside = false;
            for (int i = position[first]; i <= position[last]; i++)
            {
                bool removed = selected.Contains(stories[field.Story][i]);
                inside |= removed;
                outside |= !removed;
            }

            if (!inside || !outside)
            {
                continue;
            }

            foreach (MarkupNode e in field.Marks.Concat(field.Instruction))
            {
                e.Remove();
            }

            n++;
        }

        return n;
    }

    private static readonly string[] RangeElements = ["bookmark", "commentRange", "perm", "moveFromRange", "moveToRange", "customXmlInsRange", "customXmlDelRange", "customXmlMoveFromRange", "customXmlMoveToRange"];

    private static (string Kind, bool Start)? RangeMarker(MarkupNode e)
    {
        string local = e.LocalNameString;
        bool start = local.EndsWith("Start", StringComparison.Ordinal);
        if (!start && !local.EndsWith("End", StringComparison.Ordinal))
        {
            return null;
        }

        string kind = local[..^(start ? 5 : 3)];
        return RangeElements.Contains(kind, StringComparer.Ordinal) ? (kind, start) : null;
    }

    // The ranges with an end outside the removed paragraphs: their markers inside must stay.
    private static HashSet<(string, string)> CrossingRanges(MarkupNode body, HashSet<MarkupNode> selected)
    {
        var crossing = new HashSet<(string, string)>();
        foreach (MarkupNode e in RedactionSupport.Descendants(body))
        {
            if (RangeMarker(e) is { } marker && RedactionSupport.Attr(e, "id") is { } id && !selected.Contains(e) && !HasAncestor(e, selected))
            {
                crossing.Add((marker.Kind, id));
            }
        }

        return crossing;
    }

    private static string Empty(MarkupNode e)
    {
        var sb = new StringBuilder("<").Append(e.Name);
        foreach (MarkupAttributeRef a in e.Attributes)
        {
            sb.Append(' ').Append(Encoding.UTF8.GetString(a.RawName)).Append("=\"").Append(SecurityElement.Escape(a.Value)).Append('"');
        }

        return sb.Append("/>").ToString();
    }

    private static void Blank(MarkupNode paragraph, string mark, HashSet<(string, string)> keptRanges)
    {
        string p = RedactionSupport.Prefix(paragraph);
        foreach (MarkupNode child in paragraph.ChildElements.ToList())
        {
            if (child.LocalNameString == "pPr")
            {
                continue;
            }

            if (RangeMarker(child) is { } own && RedactionSupport.Attr(child, "id") is { } ownId && keptRanges.Contains((own.Kind, ownId)))
            {
                continue;
            }

            var keep = new StringBuilder();
            foreach (MarkupNode e in RedactionSupport.Descendants(child).Prepend(child))
            {
                if (RangeMarker(e) is { } marker && RedactionSupport.Attr(e, "id") is { } id && keptRanges.Contains((marker.Kind, id)))
                {
                    keep.Append(Empty(e));
                }
                else if (e.LocalNameString == "commentReference" && RedactionSupport.Attr(e, "id") is { } comment && keptRanges.Contains(("commentRange", comment)))
                {
                    keep.Append(CultureInfo.InvariantCulture, $"<{p}r>{Empty(e)}</{p}r>");
                }
            }

            if (keep.Length > 0)
            {
                child.InsertXmlBefore(Encoding.UTF8.GetBytes(keep.ToString()));
            }

            child.Remove();
        }

        paragraph.AppendXml(Encoding.UTF8.GetBytes($"<{p}r><{p}t xml:space=\"preserve\">{SecurityElement.Escape(mark)}</{p}t></{p}r>"));
    }

    // ECMA-376 Part 1: the two ends of a tracked move share a name. Removing one end's text removes the other's copy of it.
    private static int EmptyMoveCounterparts(MarkupNode body, HashSet<MarkupNode> selected)
    {
        var open = new Dictionary<(string Kind, string Id), string>();
        var wrappers = new List<(string Name, MarkupNode Node, bool Removed)>();
        foreach (MarkupNode e in RedactionSupport.Descendants(body))
        {
            if (RangeMarker(e) is { Kind: "moveFromRange" or "moveToRange" } marker && RedactionSupport.Attr(e, "id") is { } id)
            {
                if (marker.Start)
                {
                    open[(marker.Kind, id)] = RedactionSupport.Attr(e, "name") ?? string.Empty;
                }
                else
                {
                    open.Remove((marker.Kind, id));
                }
            }
            else if (e.LocalNameString is "moveFrom" or "moveTo" && e.ChildElements.Any())
            {
                string kind = e.LocalNameString + "Range";
                foreach (((string k, string _), string name) in open)
                {
                    if (k == kind)
                    {
                        wrappers.Add((name, e, HasAncestor(e, selected)));
                    }
                }
            }
        }

        var names = new HashSet<string>(wrappers.Where(static w => w.Removed).Select(static w => w.Name), StringComparer.Ordinal);
        int n = 0;
        foreach ((string name, MarkupNode node, bool removed) in wrappers)
        {
            if (!removed && names.Contains(name))
            {
                foreach (MarkupNode child in node.ChildElements.ToList())
                {
                    child.Remove();
                    n++;
                }
            }
        }

        return n;
    }

    // ECMA-376 Part 1: a table's caption and description describe what it holds.
    private static void TableCaptions(MarkupNode body, HashSet<MarkupNode> selected, RedactionReport report, string main)
    {
        foreach (MarkupNode table in RedactionSupport.Descendants(body).Where(static e => RedactionSupport.Is(e, NsKind.Wml, "tbl")).ToList())
        {
            if (!RedactionSupport.Descendants(table).Where(IsParagraph).All(selected.Contains))
            {
                continue;
            }

            foreach (MarkupNode e in RedactionSupport.ChildrenNamed(table, "tblPr").SelectMany(static p => p.ChildElements.ToList()).Where(static e => e.LocalNameString is "tblCaption" or "tblDescription").ToList())
            {
                e.Remove();
                report.Add("region-caption", main, 1);
            }
        }
    }

    private static void BlankStory(OpcPackage package, string main, string typeSuffix, string element, HashSet<string> ids, string mark, OfficeLimits limits, RedactionReport report)
    {
        if (ids.Count == 0)
        {
            return;
        }

        foreach (string part in RedactionSupport.RelatedParts(package, main, typeSuffix).ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                report.Unchecked("redaction.region-failed", part, "Comments or notes of the removed paragraphs could not be read.");
                continue;
            }

            var known = new HashSet<string>(package.GetRelationships(part).Select(static r => r.Id), StringComparer.Ordinal);
            var used = new HashSet<string>(StringComparer.Ordinal);
            int n = 0;
            foreach (MarkupNode e in RedactionSupport.ChildrenNamed(doc.Root, element).ToList())
            {
                if (RedactionSupport.Attr(e, "id") is { } id && ids.Contains(id))
                {
                    used.UnionWith(RedactionSupport.RelationshipIdsUsed(e, known));
                    foreach (MarkupNode c in e.ChildElements.ToList())
                    {
                        c.Remove();
                    }

                    string p = RedactionSupport.Prefix(e);
                    e.AppendXml(Encoding.UTF8.GetBytes($"<{p}p><{p}r><{p}t xml:space=\"preserve\">{SecurityElement.Escape(mark)}</{p}t></{p}r></{p}p>"));
                    n++;
                }
            }

            RedactionSupport.DropUnusedRelationships(package, part, doc, used);
            RedactionSupport.Save(package, part, doc);
            report.Add("region-" + element, part, n);
        }
    }
}
