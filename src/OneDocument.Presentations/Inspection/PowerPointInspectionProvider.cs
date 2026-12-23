using System.Linq;
using System.Globalization;
using RecursiveAI.OneDocument.Inspection;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Presentations.Inspection;

/// <summary>
/// Inspects and sanitises what only a presentation holds: comments (classic and modern) and their authors, speaker notes, hidden
/// slides and shapes placed outside the slide. Edits are made on the markup of the parts, so untouched parts stay byte-identical.
/// </summary>
internal sealed class PowerPointInspectionProvider : IInspectionProvider
{
    internal static readonly PowerPointInspectionProvider Instance = new();

    public void Inspect(InspectionSession session) => Run(session, null);

    public void Sanitize(SanitizeSession session) => Run(session, session);

    private static bool Doing(SanitizeSession? z, InspectionCategory c) => z is not null && z.Selected(c);

    private sealed record SlideEntry(MarkupNode Element, string? RelId, IPackagePart Part, int Number, string? SlideId);

    private static void Run(InspectionSession s, SanitizeSession? z)
    {
        if (s.MainPartName is null)
        {
            return;
        }

        IPackagePart? main = s.Package.FindPart(s.MainPartName);
        MarkupDocument? pres = main is null ? null : s.Markup(main);
        if (main is null || pres is null)
        {
            return;
        }

        List<SlideEntry> slides = ReadSlides(s, main, pres);
        Comments(s, z);
        Tags(s, z);
        RevisionData(s, z);
        SpeakerNotes(s, z, slides);
        NotesMasterText(s, z);
        OffSlide(s, z, pres, slides);
        HiddenSlides(s, z, main, pres, slides);
    }

    private static List<SlideEntry> ReadSlides(InspectionSession s, IPackagePart main, MarkupDocument pres)
    {
        var list = new List<SlideEntry>();
        foreach (MarkupNode lst in InspectionXml.Children(pres.Root))
        {
            if (!lst.LocalName.SequenceEqual("sldIdLst"u8))
            {
                continue;
            }

            int n = 0;
            foreach (MarkupNode e in InspectionXml.Children(lst))
            {
                n++;
                string rid = RelId(e);
                foreach (Relationship r in s.Package.GetRelationships(main.Name))
                {
                    if (r.Id == rid && s.Target(main.Name, r) is { } part)
                    {
                        list.Add(new SlideEntry(e, r.Id, part, n, SlideNumberId(e)));
                    }
                }
            }
        }

        return list;
    }

    private static string? SlideNumberId(MarkupNode e)
    {
        foreach (MarkupAttributeRef a in e.Attributes)
        {
            if (!a.IsNamespaceDeclaration && a.Prefix.Length == 0 && a.LocalName.SequenceEqual("id"u8))
            {
                return a.Value;
            }
        }

        return null;
    }

    private static string RelId(MarkupNode e)
    {
        foreach (MarkupAttributeRef a in e.Attributes)
        {
            if (!a.IsNamespaceDeclaration && a.Prefix.Length > 0 && a.LocalName.SequenceEqual("id"u8))
            {
                return a.Value;
            }
        }

        return string.Empty;
    }

    private static bool IsCommentPart(string ct) =>
        ct.EndsWith("presentationml.comments+xml", StringComparison.OrdinalIgnoreCase) || ct.EndsWith("powerpoint.comments+xml", StringComparison.OrdinalIgnoreCase);

    private static bool IsAuthorsPart(string ct) =>
        ct.EndsWith("presentationml.commentAuthors+xml", StringComparison.OrdinalIgnoreCase) || ct.EndsWith("powerpoint.authors+xml", StringComparison.OrdinalIgnoreCase);

    private static void Comments(InspectionSession s, SanitizeSession? z)
    {
        bool doing = Doing(z, InspectionCategory.Comments);
        var authors = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (IPackagePart a in s.PartsWhere(IsAuthorsPart))
        {
            if (s.Markup(a) is not { } ad)
            {
                continue;
            }

            foreach (MarkupNode e in InspectionXml.Descendants(ad.DocumentNode))
            {
                string? id = InspectionXml.Attr(e, "id"u8);
                string? name = InspectionXml.Attr(e, "name"u8);
                if (id is not null && name is not null)
                {
                    authors[id] = name;
                }
            }
        }

        foreach (IPackagePart p in s.PartsWhere(IsCommentPart))
        {
            MarkupDocument? doc = s.Markup(p);
            int n = 0;
            var names = new SortedSet<string>(StringComparer.Ordinal);
            if (doc is not null)
            {
                foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
                {
                    if (e.LocalName.SequenceEqual("cm"u8))
                    {
                        n++;
                        string key = InspectionXml.Attr(e, "authorId"u8) ?? string.Empty;
                        names.Add(authors.TryGetValue(key, out string? nm) ? nm : key);
                    }
                }
            }

            s.Add(InspectionCategory.Comments, p.Name, "comments", Math.Max(1, n), names.Count == 0 ? null : "authors: " + string.Join(", ", names));
        }

        foreach (IPackagePart a in s.PartsWhere(IsAuthorsPart))
        {
            var own = new List<string>();
            if (s.Markup(a) is { } od)
            {
                foreach (MarkupNode e in InspectionXml.Descendants(od.DocumentNode))
                {
                    if (InspectionXml.Attr(e, "name"u8) is { } nm && InspectionXml.Attr(e, "id"u8) is not null)
                    {
                        own.Add(nm);
                    }
                }
            }

            s.Add(InspectionCategory.Comments, a.Name, "comment authors", Math.Max(1, own.Count), string.Join(", ", own.Distinct().Take(5)));
        }

        if (!doing)
        {
            return;
        }

        var commentParts = s.PartsWhere(IsCommentPart).Select(p => p.Name).ToList();
        foreach (string name in commentParts)
        {
            int n = s.Markup(name) is { } d ? InspectionXml.Descendants(d.DocumentNode).Count(e => e.LocalName.SequenceEqual("cm"u8)) : 1;
            z!.RemoveEverywhere(name);
            z.Removed(InspectionCategory.Comments, name, "comments", Math.Max(1, n));
        }

        foreach (string name in s.PartsWhere(IsAuthorsPart).Select(p => p.Name).ToList())
        {
            z!.RemoveEverywhere(name);
            z.Removed(InspectionCategory.Comments, name, "comment authors");
        }
    }

    // ECMA-376 Part 1 §19.3.3 tagLst and §19.3.3.x custDataLst: free-form name/value pairs that add-ins store on the presentation, slides
    // and shapes. They are custom data, so they are reported with the custom XML parts.
    private static void Tags(InspectionSession s, SanitizeSession? z)
    {
        foreach (IPackagePart p in s.PartsWhere(ct => ct.EndsWith("presentationml.tags+xml", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            int n = s.Markup(p) is { } d ? Math.Max(1, InspectionXml.Children(d.Root).Count) : 1;
            string name = p.Name;
            s.Add(InspectionCategory.CustomXml, name, "tags (name and value pairs stored by add-ins)", n);
            if (Doing(z, InspectionCategory.CustomXml))
            {
                z!.RemoveEverywhere(name);
                z.Removed(InspectionCategory.CustomXml, name, "tags", n);
            }
        }
    }

    // Co-authoring keeps who edited what and when in parts of their own: the revision list and, since PowerPoint 2016, the change log
    // ([MS-PPTX] changesInfo). The inspector calls them revision tracking data.
    private static void RevisionData(InspectionSession s, SanitizeSession? z)
    {
        foreach (string name in s.PartsWhere(ct => ct.Contains("revisioninfo", StringComparison.OrdinalIgnoreCase) || ct.Contains("changesinfo", StringComparison.OrdinalIgnoreCase)).Select(p => p.Name).ToList())
        {
            s.Add(InspectionCategory.Revisions, name, "co-authoring revision data (who edited the file and when)");
            if (Doing(z, InspectionCategory.Revisions))
            {
                z!.RemoveEverywhere(name);
                z.Removed(InspectionCategory.Revisions, name, "co-authoring revision data");
            }
        }
    }

    // Text typed onto the notes master or the handout master prints on every page. The body placeholder's prompt text is not printed
    // and every master has it, so it is left and named as not checked.
    private static void NotesMasterText(InspectionSession s, SanitizeSession? z)
    {
        bool doing = Doing(z, InspectionCategory.SpeakerNotes);
        foreach (IPackagePart p in s.PartsWhere(ct => ct.EndsWith("presentationml.notesMaster+xml", StringComparison.OrdinalIgnoreCase)
            || ct.EndsWith("presentationml.handoutMaster+xml", StringComparison.OrdinalIgnoreCase)))
        {
            MarkupDocument? doc = doing ? z!.Edit(p) : s.Markup(p);
            if (doc is null)
            {
                continue;
            }

            var runs = new List<MarkupNode>();
            bool prompts = false;
            foreach (MarkupNode run in TextRuns(doc.DocumentNode))
            {
                MarkupNode shape = run.Parent;
                while (!shape.IsNull && !IsShape(shape))
                {
                    shape = shape.Parent;
                }

                if (!shape.IsNull && PlaceholderOf(shape) is { Type: "body" or "sldImg" })
                {
                    prompts = true;
                }
                else
                {
                    runs.Add(run);
                }
            }

            if (prompts)
            {
                s.Note(p.Name + ": the prompt text of the master's notes placeholder is not checked.");
            }

            if (runs.Count == 0)
            {
                continue;
            }

            s.Add(InspectionCategory.SpeakerNotes, p.Name, "text on the notes or handout master", runs.Count, InspectionXml.Brief(string.Join(' ', runs.Select(r => r.InnerText))));
            if (doing)
            {
                foreach (MarkupNode run in runs)
                {
                    run.Remove();
                }

                z!.Removed(InspectionCategory.SpeakerNotes, p.Name, "text on the notes or handout master", runs.Count);
            }
        }
    }

    private static void SpeakerNotes(InspectionSession s, SanitizeSession? z, List<SlideEntry> slides)
    {
        bool doing = Doing(z, InspectionCategory.SpeakerNotes);
        foreach (IPackagePart p in s.PartsWhere(ct => ct.EndsWith("presentationml.notesSlide+xml", StringComparison.OrdinalIgnoreCase)))
        {
            MarkupDocument? doc = s.Markup(p);
            string text = string.Empty;
            if (doc is not null)
            {
                var sb = new System.Text.StringBuilder();
                foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
                {
                    // Slide-number and image placeholders in a notes page hold no speaker text; only a:t runs count.
                    if (e.LocalName.SequenceEqual("t"u8) && e.NamespaceUriBytes.IndexOf("drawingml"u8) >= 0)
                    {
                        sb.Append(e.InnerText).Append(' ');
                    }
                }

                text = sb.ToString().Trim();
            }

            if (text.Length > 0)
            {
                s.Add(InspectionCategory.SpeakerNotes, p.Name, "speaker notes", 1, InspectionXml.Brief(text));
            }
        }

        if (!doing)
        {
            return;
        }

        foreach (string name in s.PartsWhere(ct => ct.EndsWith("presentationml.notesSlide+xml", StringComparison.OrdinalIgnoreCase)).Select(p => p.Name).ToList())
        {
            bool hadText = s.Findings.Any(f => f.Category == InspectionCategory.SpeakerNotes && f.Location == name);
            z!.RemoveEverywhere(name);
            if (hadText)
            {
                z.Removed(InspectionCategory.SpeakerNotes, name, "speaker notes");
            }
        }

        _ = slides;
    }

    private static (long W, long H) SlideSize(MarkupDocument pres)
    {
        foreach (MarkupNode e in InspectionXml.Children(pres.Root))
        {
            if (e.LocalName.SequenceEqual("sldSz"u8)
                && long.TryParse(InspectionXml.Attr(e, "cx"u8), NumberStyles.None, CultureInfo.InvariantCulture, out long cx)
                && long.TryParse(InspectionXml.Attr(e, "cy"u8), NumberStyles.None, CultureInfo.InvariantCulture, out long cy))
            {
                return (cx, cy);
            }
        }

        return (0, 0);
    }

    // ECMA-376 Part 1 §19.2.1.34 sldSz and §20.1.7.4 xfrm: a shape whose drawn box lies wholly outside 0..cx, 0..cy is never seen in a
    // show. Layouts and masters are looked at too; a placeholder there keeps its box, which slides inherit, and loses only its words.
    private static void OffSlide(InspectionSession s, SanitizeSession? z, MarkupDocument pres, List<SlideEntry> slides)
    {
        bool doing = Doing(z, InspectionCategory.OffSlideContent);
        (long w, long h) = SlideSize(pres);
        if (w <= 0 || h <= 0)
        {
            return;
        }

        var surfaces = new List<(IPackagePart Part, string Where, bool Slide)>();
        foreach (SlideEntry sl in slides)
        {
            surfaces.Add((sl.Part, "slide " + sl.Number.ToString(CultureInfo.InvariantCulture) + " (" + sl.Part.Name + ")", true));
        }

        foreach (IPackagePart p in s.PartsWhere(ct => ct.EndsWith("presentationml.slideLayout+xml", StringComparison.OrdinalIgnoreCase)))
        {
            surfaces.Add((p, "slide layout (" + p.Name + ")", false));
        }

        foreach (IPackagePart p in s.PartsWhere(ct => ct.EndsWith("presentationml.slideMaster+xml", StringComparison.OrdinalIgnoreCase)))
        {
            surfaces.Add((p, "slide master (" + p.Name + ")", false));
        }

        foreach ((IPackagePart part, string surface, bool isSlide) in surfaces)
        {
            MarkupDocument? doc = doing ? z!.Edit(part) : s.Markup(part);
            if (doc is null)
            {
                continue;
            }

            MarkupNode tree = ShapeTree(doc);
            if (tree.IsNull)
            {
                continue;
            }

            foreach (MarkupNode item in InspectionXml.Children(tree))
            {
                // Markup-compatibility alternatives are one object: it is off the slide when every alternative that has a box is.
                List<MarkupNode> shapes = item.LocalName.SequenceEqual("AlternateContent"u8)
                    ? [.. InspectionXml.Descendants(item).Where(e => IsShape(e) && (e.Parent.LocalName.SequenceEqual("Choice"u8) || e.Parent.LocalName.SequenceEqual("Fallback"u8)))]
                    : IsShape(item) ? [item] : [];
                bool boxed = false;
                bool outside = true;
                foreach (MarkupNode shape in shapes)
                {
                    if (TryBox(shape, out Box box) || (PlaceholderOf(shape) is { } ph && TryInheritedBox(s, part, ph, out box)))
                    {
                        boxed = true;
                        outside &= box.Outside(w, h);
                    }
                }

                if (!boxed || !outside)
                {
                    OffSlideInGroup(s, z, item, surface, w, h);
                    continue;
                }

                bool keepBox = !isSlide && shapes.Any(e => PlaceholderOf(e) is not null);
                List<MarkupNode> words = keepBox ? TextRuns(item) : [];
                // A picture in such a placeholder is what layouts and slides inherit; it is named and left.
                if (keepBox && InspectionXml.Find(item, "drawingml"u8, "blip"u8).Count > 0)
                {
                    Stays(s, z, surface + "!" + NameOf(item), "picture of a placeholder outside the slide", "A placeholder's picture is inherited by slides and is not removed. Remove it in PowerPoint, then sanitise again.");
                }

                if (keepBox && words.Count == 0)
                {
                    continue;
                }

                string id = "?";
                string name = "shape";
                foreach (MarkupNode c in InspectionXml.Descendants(item))
                {
                    if (c.LocalName.SequenceEqual("cNvPr"u8))
                    {
                        id = InspectionXml.Attr(c, "id"u8) ?? "?";
                        name = InspectionXml.Attr(c, "name"u8) ?? "shape";
                        break;
                    }
                }

                string where = surface + "!" + name;
                s.Add(InspectionCategory.OffSlideContent, where, keepBox ? "text of a placeholder outside the slide" : "shape outside the slide", 1, InspectionXml.Brief(item.InnerText));
                if (!doing)
                {
                    continue;
                }

                if (keepBox)
                {
                    foreach (MarkupNode run in words)
                    {
                        run.Remove();
                    }

                    z!.Removed(InspectionCategory.OffSlideContent, where, "text of a placeholder outside the slide");
                    continue;
                }

                if (HasAnimation(doc, id))
                {
                    z!.NotRemoved(InspectionCategory.OffSlideContent, "sanitize.referenced", where, "An animation refers to the shape (it may fly in from off the slide).");
                    continue;
                }

                z!.RemoveSubtree(part.Name, item);
                z.Removed(InspectionCategory.OffSlideContent, where, "shape outside the slide");
            }
        }
    }

    private static void Stays(InspectionSession s, SanitizeSession? z, string where, string description, string reason)
    {
        s.Add(InspectionCategory.OffSlideContent, where, description);
        if (Doing(z, InspectionCategory.OffSlideContent))
        {
            z!.NotRemoved(InspectionCategory.OffSlideContent, "sanitize.unsupported-construct", where, reason);
        }
    }

    private static string NameOf(MarkupNode shape) =>
        InspectionXml.Descendants(shape).Where(c => c.LocalName.SequenceEqual("cNvPr"u8)).Select(c => InspectionXml.Attr(c, "name"u8)).FirstOrDefault() ?? "shape";

    // A group that reaches onto the slide can still hold shapes that lie wholly off it (ECMA-376 Part 1 §20.1.7.5 xfrm of a group: its
    // children are placed in the box chOff, chExt, which is mapped onto off, ext). Those with something to read are named; taking one out
    // of its group is not done. Rotated groups are judged by their own box.
    private static void OffSlideInGroup(InspectionSession s, SanitizeSession? z, MarkupNode item, string surface, long width, long height)
    {
        var groups = new Stack<(MarkupNode Group, double ScaleX, double ScaleY, double X, double Y)>();
        if (item.LocalName.SequenceEqual("grpSp"u8))
        {
            groups.Push((item, 1, 1, 0, 0));
        }

        while (groups.Count > 0)
        {
            (MarkupNode group, double sx, double sy, double dx, double dy) = groups.Pop();
            if (!TryBox(group, out Box box) || box.Rotation != 0
                || InspectionXml.Children(group).Where(c => c.LocalName.SequenceEqual("grpSpPr"u8)).SelectMany(InspectionXml.Children).FirstOrDefault(c => c.LocalName.SequenceEqual("xfrm"u8)) is not { IsNull: false } xfrm
                || !TryPair(xfrm, "chOff"u8, "x"u8, "y"u8, out long cx, out long cy) || !TryPair(xfrm, "chExt"u8, "cx"u8, "cy"u8, out long cw, out long ch))
            {
                continue;
            }

            double innerX = cw == 0 ? 1 : (double)box.Width / cw;
            double innerY = ch == 0 ? 1 : (double)box.Height / ch;
            double offsetX = dx + (sx * (box.X - (cx * innerX)));
            double offsetY = dy + (sy * (box.Y - (cy * innerY)));
            double scaleX = sx * innerX;
            double scaleY = sy * innerY;
            foreach (MarkupNode child in InspectionXml.Children(group).Where(IsShape))
            {
                if (TryBox(child, out Box inner))
                {
                    var placed = new Box((long)(offsetX + (scaleX * inner.X)), (long)(offsetY + (scaleY * inner.Y)), (long)(scaleX * inner.Width), (long)(scaleY * inner.Height), inner.Rotation);
                    if (placed.Outside(width, height))
                    {
                        if (TextRuns(child).Count > 0 || InspectionXml.Find(child, "drawingml"u8, "blip"u8).Count > 0
                            || InspectionXml.Descendants(child).Any(c => c.LocalName.SequenceEqual("cNvPr"u8) && InspectionXml.Attr(c, "descr"u8) is { Length: > 0 }))
                        {
                            Stays(s, z, surface + "!" + NameOf(child), "shape outside the slide, in a group", "It is part of a group that reaches onto the slide. Ungroup it or remove it in PowerPoint, then sanitise again.");
                        }

                        continue;
                    }
                }

                if (child.LocalName.SequenceEqual("grpSp"u8))
                {
                    groups.Push((child, scaleX, scaleY, offsetX, offsetY));
                }
            }
        }
    }

    private static bool TryPair(MarkupNode xfrm, ReadOnlySpan<byte> element, ReadOnlySpan<byte> first, ReadOnlySpan<byte> second, out long a, out long b)
    {
        foreach (MarkupNode c in InspectionXml.Children(xfrm))
        {
            if (c.LocalName.SequenceEqual(element))
            {
                b = 0;
                return long.TryParse(InspectionXml.Attr(c, first), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out a)
                    && long.TryParse(InspectionXml.Attr(c, second), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out b);
            }
        }

        a = 0;
        b = 0;
        return false;
    }

    private static MarkupNode ShapeTree(MarkupDocument doc)
    {
        foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
        {
            if (e.LocalName.SequenceEqual("spTree"u8))
            {
                return e;
            }
        }

        return default;
    }

    private static bool IsShape(MarkupNode e)
    {
        ReadOnlySpan<byte> n = e.LocalName;
        return n.SequenceEqual("sp"u8) || n.SequenceEqual("pic"u8) || n.SequenceEqual("grpSp"u8) || n.SequenceEqual("graphicFrame"u8)
            || n.SequenceEqual("cxnSp"u8) || n.SequenceEqual("contentPart"u8);
    }

    // The literal text runs under a node; fields (slide number, date) are generated text and are not among them.
    private static List<MarkupNode> TextRuns(MarkupNode node) =>
        [.. InspectionXml.Descendants(node).Where(e => InspectionXml.Is(e, "drawingml"u8, "r"u8) && !e.InnerText.AsSpan().IsWhiteSpace())];

    // ECMA-376 Part 1 §19.3.1.36 ph: the placeholder type and index of a shape, or null when it is not a placeholder.
    private static (string Type, string? Index)? PlaceholderOf(MarkupNode shape)
    {
        foreach (MarkupNode nv in InspectionXml.Children(shape))
        {
            foreach (MarkupNode pr in InspectionXml.Children(nv))
            {
                if (!pr.LocalName.SequenceEqual("nvPr"u8))
                {
                    continue;
                }

                foreach (MarkupNode ph in InspectionXml.Children(pr))
                {
                    if (ph.LocalName.SequenceEqual("ph"u8))
                    {
                        return (InspectionXml.Attr(ph, "type"u8) ?? "obj", InspectionXml.Attr(ph, "idx"u8));
                    }
                }
            }
        }

        return null;
    }

    // ECMA-376 Part 1 §19.3.1.36 (ph): a placeholder without its own xfrm takes the box of the matching placeholder on the layout
    // (matched by index, else by type), and that one takes it from the master (matched by type).
    private static bool TryInheritedBox(InspectionSession s, IPackagePart part, (string Type, string? Index) ph, out Box box)
    {
        box = default;
        for (int level = 0; level < 2; level++)
        {
            bool fromLayout = s.TargetsOf(part.Name, "/slideLayout").Count > 0;
            List<IPackagePart> parents = s.TargetsOf(part.Name, fromLayout ? "/slideLayout" : "/slideMaster");
            if (parents.Count == 0 || s.Markup(parents[0]) is not { } doc)
            {
                return false;
            }

            part = parents[0];
            MarkupNode tree = ShapeTree(doc);
            if (tree.IsNull)
            {
                return false;
            }

            foreach (MarkupNode shape in InspectionXml.Descendants(tree))
            {
                if (!IsShape(shape) || PlaceholderOf(shape) is not { } other)
                {
                    continue;
                }

                bool match = fromLayout && ph.Index is not null ? other.Index == ph.Index : Family(other.Type) == Family(ph.Type);
                if (!match)
                {
                    continue;
                }

                if (TryBox(shape, out box))
                {
                    return true;
                }

                ph = other;
                break;
            }
        }

        return false;

        static string Family(string type) => type switch { "ctrTitle" => "title", "subTitle" or "obj" => "body", _ => type };
    }

    private readonly record struct Box(long X, long Y, long Width, long Height, long Rotation)
    {
        // The drawn box of a rotated shape is the bounding box of its turned corners, about the same centre (§20.1.10.3 ST_Angle).
        internal bool Outside(long slideWidth, long slideHeight)
        {
            double angle = Rotation / 60000.0 * Math.PI / 180.0;
            double cos = Math.Abs(Math.Cos(angle));
            double sin = Math.Abs(Math.Sin(angle));
            double halfWidth = Rotation == 0 ? Width / 2.0 : ((Width * cos) + (Height * sin)) / 2.0;
            double halfHeight = Rotation == 0 ? Height / 2.0 : ((Width * sin) + (Height * cos)) / 2.0;
            double x = X + (Width / 2.0);
            double y = Y + (Height / 2.0);
            // A line has no thickness in one direction, and on the edge of the slide it is still drawn.
            static bool Beyond(double low, double high, double limit) => high < 0 || low > limit || (low != high && (high <= 0 || low >= limit));
            return Beyond(x - halfWidth, x + halfWidth, slideWidth) || Beyond(y - halfHeight, y + halfHeight, slideHeight);
        }
    }

    private static bool HasAnimation(MarkupDocument doc, string id)
    {
        foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
        {
            if (e.LocalName.SequenceEqual("spTgt"u8) && InspectionXml.Attr(e, "spid"u8) == id)
            {
                return true;
            }
        }

        return false;
    }

    private static bool TryBox(MarkupNode shape, out Box box)
    {
        box = default;
        long x = 0;
        long y = 0;
        long cx = 0;
        long cy = 0;
        foreach (MarkupNode e in InspectionXml.Descendants(shape))
        {
            if (!e.LocalName.SequenceEqual("xfrm"u8))
            {
                continue;
            }

            // Only the shape's own xfrm: its spPr/grpSpPr child, or the graphic frame's xfrm; not those of grouped children.
            MarkupNode parent = e.Parent;
            bool own = parent == shape || parent.Parent == shape;
            if (!own)
            {
                continue;
            }

            _ = long.TryParse(InspectionXml.Attr(e, "rot"u8), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long rot);
            bool gotOff = false;
            bool gotExt = false;
            foreach (MarkupNode c in InspectionXml.Children(e))
            {
                if (c.LocalName.SequenceEqual("off"u8))
                {
                    gotOff = long.TryParse(InspectionXml.Attr(c, "x"u8), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out x)
                        & long.TryParse(InspectionXml.Attr(c, "y"u8), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out y);
                }
                else if (c.LocalName.SequenceEqual("ext"u8))
                {
                    gotExt = long.TryParse(InspectionXml.Attr(c, "cx"u8), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out cx)
                        & long.TryParse(InspectionXml.Attr(c, "cy"u8), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out cy);
                }
            }

            box = new Box(x, y, cx, cy, rot);
            return gotOff && gotExt;
        }

        return false;
    }

    private static void HiddenSlides(InspectionSession s, SanitizeSession? z, IPackagePart main, MarkupDocument pres, List<SlideEntry> slides)
    {
        bool doing = Doing(z, InspectionCategory.HiddenSlides);
        var hidden = new List<SlideEntry>();
        foreach (SlideEntry sl in slides)
        {
            MarkupDocument? doc = s.Markup(sl.Part);
            if (doc is not null && InspectionXml.Attr(doc.Root, "show"u8) is "0" or "false")
            {
                hidden.Add(sl);
                s.Add(InspectionCategory.HiddenSlides, "slide " + sl.Number.ToString(CultureInfo.InvariantCulture) + " (" + sl.Part.Name + ")", "hidden slide", 1, InspectionXml.Brief(doc.Root.InnerText, 60));
            }
        }

        if (!doing || hidden.Count == 0)
        {
            return;
        }

        if (hidden.Count == slides.Count)
        {
            foreach (SlideEntry sl in hidden)
            {
                z!.NotRemoved(InspectionCategory.HiddenSlides, "sanitize.unsupported-construct", sl.Part.Name, "Every slide is hidden; removing them all would leave an empty presentation.");
            }

            return;
        }

        z!.Edit(main);
        var removedIds = new HashSet<string>(StringComparer.Ordinal);
        var removedRels = new List<string>();
        foreach (SlideEntry sl in hidden)
        {
            string where = "slide " + sl.Number.ToString(CultureInfo.InvariantCulture) + " (" + sl.Part.Name + ")";
            List<string?> owners = z.OwnersOf(sl.Part.Name);
            string? other = owners.FirstOrDefault(o => o is not null && !string.Equals(o, main.Name, StringComparison.OrdinalIgnoreCase)
                && z.Package.FindPart(o) is { } op && !op.ContentType.EndsWith("notesSlide+xml", StringComparison.OrdinalIgnoreCase));
            if (other is not null)
            {
                z.NotRemoved(InspectionCategory.HiddenSlides, "sanitize.referenced", where, other + " links to the slide.");
                continue;
            }

            if (sl.SlideId is not null)
            {
                removedIds.Add(sl.SlideId);
            }

            removedRels.Add(sl.RelId ?? string.Empty);
            z.Removed(InspectionCategory.HiddenSlides, where, "hidden slide with its notes");
        }

        // The id list entry, section lists and custom shows name the slide by r:id or by slide id; all of them go.
        z.Unlink(main.Name, removedRels);
        foreach (MarkupNode e in InspectionXml.Descendants(pres.DocumentNode))
        {
            if (e.LocalName.SequenceEqual("sldId"u8) && e.Parent.LocalName.SequenceEqual("sldIdLst"u8) && !e.Parent.Parent.LocalName.SequenceEqual("presentation"u8)
                && removedIds.Contains(SlideNumberId(e) ?? string.Empty) && InspectionXml.IsAttached(e))
            {
                e.Remove();
            }
        }

        foreach (IPackagePart app in z.TargetsOf(null, "/extended-properties"))
        {
            if (z.Edit(app) is { } ad)
            {
                foreach (MarkupNode c in InspectionXml.Children(ad.Root))
                {
                    if (c.LocalName.SequenceEqual("TitlesOfParts"u8) || c.LocalName.SequenceEqual("HeadingPairs"u8))
                    {
                        c.Remove();
                    }
                }
            }
        }

    }
}
