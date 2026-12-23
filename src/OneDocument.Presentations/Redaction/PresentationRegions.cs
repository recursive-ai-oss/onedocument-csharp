using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Redaction;

// Slide and shape regions of a presentation. A removed slide takes its notes and everything only it used; a removed shape takes its
// pictures, charts and embedded objects, and the slide's animations when they named it.
internal static class PresentationRegions
{
    private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string RelNsStrict = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    public static void Apply(OpcPackage package, RedactionPlan plan, RedactionReport report, OfficeLimits limits)
    {
        foreach (RedactionRegion region in plan.Regions)
        {
            if (region is not (ShapeRegion or SlideRegion))
            {
                report.Gap("redaction.region-not-applicable", region.GetType().Name, "Only slide and shape regions apply to a presentation.");
            }
        }

        string? main = RedactionSupport.MainPart(package);
        MarkupDocument? presentation = main is null ? null : RedactionSupport.Load(package, main, limits);
        if (main is null || presentation is null || presentation.Root.IsNull)
        {
            report.Gap("redaction.region-failed", "/", "The presentation part could not be read.");
            return;
        }

        MarkupNode list = RedactionSupport.ChildrenNamed(presentation.Root, "sldIdLst").FirstOrDefault();
        List<MarkupNode> ids = list.IsNull ? [] : RedactionSupport.ChildrenNamed(list, "sldId").ToList();
        string?[] slideParts = ids.Select(i => RelId(i) is { } rid ? RedactionSupport.RelatedPart(package, main, rid) : null).ToArray();
        HashSet<string> before = RedactionSupport.Reachable(package);
        var removedText = new List<string>();
        var redrawn = new HashSet<string>(StringComparer.Ordinal); // ids of slides that lost a shape
        bool removed = false;

        // Shapes first (slide numbers refer to the slides as they were), then whole slides.
        foreach (ShapeRegion shape in plan.Regions.OfType<ShapeRegion>())
        {
            if (shape.SlideNumber > slideParts.Length || slideParts[shape.SlideNumber - 1] is not { } part)
            {
                report.Gap("redaction.region-failed", "slide " + shape.SlideNumber, "There is no such slide.");
                continue;
            }

            if (Shape(package, part, shape, removedText, report, limits))
            {
                removed = true;
                if (ids[shape.SlideNumber - 1].GetAttribute("id") is { } slideId)
                {
                    redrawn.Add(slideId);
                }
            }
        }

        var drop = plan.Regions.OfType<SlideRegion>().Select(static s => s.SlideNumber).Distinct().OrderByDescending(static n => n).ToList();
        var dropped = new List<(string? Id, string? RelId)>();
        var droppedParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (int number in drop)
        {
            if (number > ids.Count)
            {
                report.Gap("redaction.region-failed", "slide " + number, "There is no such slide.");
                continue;
            }

            MarkupNode id = ids[number - 1];
            dropped.Add((id.GetAttribute("id"), RelId(id)));
            if (slideParts[number - 1] is { } droppedPart)
            {
                droppedParts.Add(droppedPart);
                if (RedactionSupport.Load(package, droppedPart, limits) is { Root.IsNull: false } slide)
                {
                    Text(slide.Root, removedText);
                }
            }

            id.Remove();
            report.Add("region-slide", FormattableString.Invariant($"{slideParts[number - 1]}!slide {number}"), 1);
        }

        // A zoom shows a picture of the slide it leads to, taken before anything was removed from it.
        var staleSlides = new HashSet<string>(redrawn, StringComparer.Ordinal);
        staleSlides.UnionWith(dropped.Where(static d => d.Id is not null).Select(static d => d.Id!));
        if (staleSlides.Count > 0)
        {
            RemoveZooms(package, presentation, staleSlides, droppedParts, removedText, report, limits);
        }

        if (dropped.Count > 0)
        {
            RemoveSlideReferences(package, main, presentation, dropped, limits);
            RemoveViewReferences(package, droppedParts, limits);
            RemoveLinksToSlides(package, droppedParts, report, limits);
        }

        if (dropped.Count > 0 || removed)
        {
            DropSlideTitles(package, limits);
            DropHistory(package, main, report);
            RegionRemoval.DerivedTitles(package, removedText, report, limits);
        }

        RedactionSupport.Save(package, main, presentation);
        _ = RedactionSupport.RemoveNewlyUnreachable(package, before, report);
    }

    private static string? RelId(MarkupNode e) => e.GetAttribute(RelNs, "id") ?? e.GetAttribute(RelNsStrict, "id");

    private static void RemoveSlideReferences(OpcPackage package, string main, MarkupDocument presentation, List<(string? Id, string? RelId)> dropped, OfficeLimits limits)
    {
        var relIds = new HashSet<string>(dropped.Where(static d => d.RelId is not null).Select(static d => d.RelId!), StringComparer.Ordinal);
        var slideIds = new HashSet<string>(dropped.Where(static d => d.Id is not null).Select(static d => d.Id!), StringComparer.Ordinal);

        // Sections and custom shows name slides too.
        foreach (MarkupNode e in RedactionSupport.Descendants(presentation.Root).ToList())
        {
            string local = e.LocalNameString;
            if (local == "sldId" && e.Parent.LocalNameString == "sldIdLst" && e.Parent.Parent.LocalNameString == "section" && e.GetAttribute("id") is { } sid && slideIds.Contains(sid))
            {
                e.Remove();
            }
            else if (local == "sld" && e.Parent.LocalNameString == "sldLst" && RelId(e) is { } rid && relIds.Contains(rid))
            {
                e.Remove();
            }
        }

        IReadOnlyList<Relationship> rels = package.GetRelationships(main);
        package.SetRelationships(main, [.. rels.Where(r => !relIds.Contains(r.Id))]);
    }

    // A slide that another slide jumps to is reachable through that link and would stay in the file whole. The link goes with the slide:
    // the hyperlink element is removed and so is the relationship.
    private static void RemoveLinksToSlides(OpcPackage package, HashSet<string> droppedParts, RedactionReport report, OfficeLimits limits)
    {
        foreach (string owner in package.Parts.Select(static p => p.Name).ToList())
        {
            if (droppedParts.Contains(owner))
            {
                continue;
            }

            var linkIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (Relationship r in package.GetRelationships(owner))
            {
                if (RedactionSupport.Resolve(package, owner, r) is { } target && droppedParts.Contains(target))
                {
                    linkIds.Add(r.Id);
                }
            }

            if (linkIds.Count == 0)
            {
                continue;
            }

            MarkupDocument? doc = RedactionSupport.Load(package, owner, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            foreach (MarkupNode e in RedactionSupport.Descendants(doc.Root).Where(e => e.LocalNameString.StartsWith("hlink", StringComparison.Ordinal) && UsesAny(e, linkIds)).ToList())
            {
                e.Remove();
            }

            RedactionSupport.DropUnusedRelationships(package, owner, doc, linkIds);
            RedactionSupport.Save(package, owner, doc);
            report.Add("region-link", owner, linkIds.Count);
            if (package.GetRelationships(owner).Any(r => linkIds.Contains(r.Id)))
            {
                report.Gap("redaction.region-failed", owner, "A removed slide is still referenced from here by something other than a hyperlink, so its part was kept.");
            }
        }
    }

    private static bool UsesAny(MarkupNode e, HashSet<string> ids)
    {
        foreach (MarkupAttributeRef a in e.Attributes)
        {
            if (!a.IsNamespaceDeclaration && ids.Contains(a.Value))
            {
                return true;
            }
        }

        return false;
    }

    // The extended properties list every slide title; they would outlive a removed slide.
    private static void DropSlideTitles(OpcPackage package, OfficeLimits limits)
    {
        foreach (string app in package.Parts.Where(static p => p.Name.EndsWith("/docProps/app.xml", StringComparison.OrdinalIgnoreCase)).Select(static p => p.Name).ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(package, app, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            foreach (MarkupNode e in doc.Root.ChildElements.Where(static e => e.LocalNameString is "TitlesOfParts" or "HeadingPairs").ToList())
            {
                e.Remove();
            }

            RedactionSupport.Save(package, app, doc);
        }
    }

    private static bool Shape(OpcPackage package, string part, ShapeRegion region, List<string> removedText, RedactionReport report, OfficeLimits limits)
    {
        MarkupDocument? doc = RedactionSupport.Load(package, part, limits);
        if (doc is null || doc.Root.IsNull)
        {
            report.Gap("redaction.region-failed", part, "The slide part could not be read.");
            return false;
        }

        var known = new HashSet<string>(package.GetRelationships(part).Select(static r => r.Id), StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.Ordinal);
        var removedIds = new HashSet<string>(StringComparer.Ordinal);
        var removedShapes = new List<MarkupNode>();
        var diagramDrawings = new HashSet<string>(StringComparer.Ordinal);
        var legacyShapes = new HashSet<string>(StringComparer.Ordinal);
        bool diagrams = false;
        int n = 0;
        foreach (MarkupNode shape in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp").ToList())
        {
            MarkupNode nv = shape.ChildElements.FirstOrDefault(static c => c.LocalNameString.StartsWith("nv", StringComparison.Ordinal));
            MarkupNode props = nv.IsNull ? default : RedactionSupport.ChildrenNamed(nv, "cNvPr").FirstOrDefault();
            if (props.IsNull)
            {
                continue;
            }

            bool hit = region.Name is not null
                ? string.Equals(props.GetAttribute("name"), region.Name, StringComparison.Ordinal)
                : props.GetAttribute("id") == region.ShapeId!.Value.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (!hit || IsInside(shape, removedShapes))
            {
                continue;
            }

            used.UnionWith(RedactionSupport.RelationshipIdsUsed(shape, known));
            foreach (MarkupNode d in RedactionSupport.Descendants(shape).Prepend(props).Where(static e => e.LocalNameString == "cNvPr"))
            {
                if (d.GetAttribute("id") is { } id)
                {
                    removedIds.Add(id);
                }
            }

            diagramDrawings.UnionWith(RegionRemoval.DiagramDrawings(package, part, shape, limits, out bool diagram));
            diagrams |= diagram;
            legacyShapes.UnionWith(RedactionSupport.Descendants(shape).Select(static e => e.GetAttribute("spid")).OfType<string>());
            Text(shape, removedText);
            shape.Remove();
            removedShapes.Add(shape);
            n++;
        }

        RemoveTiming(doc, part, removedIds, report);
        RedactionSupport.DropUnusedRelationships(package, part, doc, used);
        if (diagrams)
        {
            RegionRemoval.DropDiagramDrawings(package, part, doc, diagramDrawings, report, limits);
        }

        RedactionSupport.Save(package, part, doc);
        string asked = FormattableString.Invariant($"slide {region.SlideNumber} shape ") + (region.Name ?? FormattableString.Invariant($"id {region.ShapeId}"));
        report.Add("region-shape", part + "!" + asked, n);
        if (n == 0)
        {
            report.Gap("redaction.region-failed", part, "No shape on the slide has this name or id (" + asked + ").");
            return false;
        }

        LegacyPreviews(package, part, legacyShapes, report, limits);
        ShapeComments(package, part, removedIds, report, limits);
        return true;
    }

    // Animations that name a removed shape would dangle; the slide's timing is dropped whole.
    private static void RemoveTiming(MarkupDocument doc, string part, HashSet<string> removedIds, RedactionReport report)
    {
        foreach (MarkupNode timing in doc.Root.ChildElements.Where(static e => e.LocalNameString == "timing").ToList())
        {
            if (RedactionSupport.Descendants(timing).Any(e => e.GetAttribute("spid") is { } spid && removedIds.Contains(spid)))
            {
                timing.Remove();
                report.Gap("redaction.animations-removed", part, "The slide's animations named a removed shape and were removed.");
            }
        }
    }

    private static void Text(MarkupNode subtree, List<string> into)
    {
        foreach (MarkupNode p in RedactionSupport.Descendants(subtree).Where(static e => e.LocalNameString == "p"))
        {
            string text = string.Concat(RedactionSupport.Descendants(p).Where(static e => e.LocalNameString == "t").Select(static t => t.InnerText));
            if (text.Length > 0)
            {
                into.Add(text);
            }
        }
    }

    // [MS-PPTX]: slide, section and summary zooms hold a picture of the slide they lead to. A zoom that leads to a slide that lost
    // something is removed whole, because the picture was taken before.
    private static void RemoveZooms(OpcPackage package, MarkupDocument presentation, HashSet<string> slideIds, HashSet<string> droppedParts, List<string> removedText, RedactionReport report, OfficeLimits limits)
    {
        var sections = new HashSet<string>(RedactionSupport.Descendants(presentation.Root)
            .Where(e => e.LocalNameString == "section" && RedactionSupport.Descendants(e).Any(s => s.LocalNameString == "sldId" && s.GetAttribute("id") is { } id && slideIds.Contains(id)))
            .Select(static e => e.GetAttribute("id")).OfType<string>(), StringComparer.OrdinalIgnoreCase);
        foreach (string part in package.Parts.Where(static p => p.ContentType.Contains("presentationml.slide+xml", StringComparison.Ordinal)).Select(static p => p.Name).ToList())
        {
            MarkupDocument? doc = droppedParts.Contains(part) ? null : RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            var frames = new List<MarkupNode>();
            foreach (MarkupNode zoom in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString.EndsWith("ZmObj", StringComparison.Ordinal)))
            {
                if ((zoom.GetAttribute("sldId") is { } slide && slideIds.Contains(slide)) || (zoom.GetAttribute("sectionId") is { } section && sections.Contains(section)))
                {
                    MarkupNode frame = zoom;
                    while (!frame.Parent.IsNull && frame.Parent.LocalNameString is not ("spTree" or "grpSp"))
                    {
                        frame = frame.Parent;
                    }

                    if (!frame.Parent.IsNull && !frames.Contains(frame))
                    {
                        frames.Add(frame);
                    }
                }
            }

            if (frames.Count == 0)
            {
                continue;
            }

            var known = new HashSet<string>(package.GetRelationships(part).Select(static r => r.Id), StringComparer.Ordinal);
            var used = new HashSet<string>(StringComparer.Ordinal);
            var removedIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (MarkupNode frame in frames)
            {
                used.UnionWith(RedactionSupport.RelationshipIdsUsed(frame, known));
                removedIds.UnionWith(RedactionSupport.Descendants(frame).Where(static e => e.LocalNameString == "cNvPr").Select(static e => e.GetAttribute("id")).OfType<string>());
                Text(frame, removedText);
                frame.Remove();
            }

            RemoveTiming(doc, part, removedIds, report);
            RedactionSupport.DropUnusedRelationships(package, part, doc, used);
            RedactionSupport.Save(package, part, doc);
            report.Add("region-zoom", part, frames.Count);
        }
    }

    // The legacy drawing of a slide holds the picture of an embedded object or control, under the shape id the slide names.
    private static void LegacyPreviews(OpcPackage package, string slide, HashSet<string> shapeIds, RedactionReport report, OfficeLimits limits)
    {
        if (shapeIds.Count == 0)
        {
            return;
        }

        foreach (string part in RedactionSupport.RelatedParts(package, slide, "/vmlDrawing").ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                report.Unchecked("redaction.region-failed", part, "The picture of a removed object is kept in a drawing that could not be read.");
                continue;
            }

            var known = new HashSet<string>(package.GetRelationships(part).Select(static r => r.Id), StringComparer.Ordinal);
            var used = new HashSet<string>(StringComparer.Ordinal);
            int n = 0;
            foreach (MarkupNode shape in RedactionSupport.Descendants(doc.Root).Where(e => e.LocalNameString == "shape"
                && ((e.GetAttribute("id") is { } id && shapeIds.Contains(id)) || (RedactionSupport.Attr(e, "spid") is { } spid && shapeIds.Contains(spid)))).ToList())
            {
                used.UnionWith(RedactionSupport.RelationshipIdsUsed(shape, known));
                shape.Remove();
                n++;
            }

            RedactionSupport.DropUnusedRelationships(package, part, doc, used);
            RedactionSupport.Save(package, part, doc);
            report.Add("region-drawing", part, n);
        }
    }

    // [MS-PPTX]: a modern comment can be anchored to a shape by its id; it goes with the shape.
    private static void ShapeComments(OpcPackage package, string slide, HashSet<string> shapeIds, RedactionReport report, OfficeLimits limits)
    {
        foreach (string part in RedactionSupport.RelatedParts(package, slide, "/comments").ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            int n = 0;
            foreach (MarkupNode comment in doc.Root.ChildElements.Where(static e => e.LocalNameString == "cm").ToList())
            {
                if (RedactionSupport.Descendants(comment).Any(e => e.LocalNameString is "spMk" or "picMk" or "graphicFrameMk" or "grpSpMk" or "cxnSpMk" && e.GetAttribute("id") is { } id && shapeIds.Contains(id)))
                {
                    comment.Remove();
                    n++;
                }
            }

            RedactionSupport.Save(package, part, doc);
            report.Add("region-comment", part, n);
        }
    }

    // The saved view lists slides by relationship; a removed slide must not stay reachable through it.
    private static void RemoveViewReferences(OpcPackage package, HashSet<string> droppedParts, OfficeLimits limits)
    {
        foreach (string part in package.Parts.Where(static p => p.ContentType.Contains("viewProps+xml", StringComparison.Ordinal)).Select(static p => p.Name).ToList())
        {
            var gone = new HashSet<string>(package.GetRelationships(part).Where(r => RedactionSupport.Resolve(package, part, r) is { } t && droppedParts.Contains(t)).Select(static r => r.Id), StringComparer.Ordinal);
            MarkupDocument? doc = gone.Count == 0 ? null : RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            foreach (MarkupNode slide in RedactionSupport.Descendants(doc.Root).Where(e => e.LocalNameString == "sld" && RelId(e) is { } rid && gone.Contains(rid)).ToList())
            {
                MarkupNode list = slide.Parent;
                slide.Remove();
                if (!list.ChildElements.Any())
                {
                    list.Remove();
                }
            }

            RedactionSupport.DropUnusedRelationships(package, part, doc, gone);
            RedactionSupport.Save(package, part, doc);
        }
    }

    // [MS-PPTX]: the change history keeps earlier text of slides and shapes. It is optional, so it goes whole.
    private static void DropHistory(OpcPackage package, string main, RedactionReport report)
    {
        var rels = package.GetRelationships(main).ToList();
        int n = rels.RemoveAll(static r => r.Type.EndsWith("/changesInfo", StringComparison.Ordinal));
        if (n > 0)
        {
            package.SetRelationships(main, rels);
            report.Add("region-history", main, n);
        }
    }

    private static bool IsInside(MarkupNode node, List<MarkupNode> removed)
    {
        for (MarkupNode n = node.Parent; !n.IsNull; n = n.Parent)
        {
            if (removed.Contains(n))
            {
                return true;
            }
        }

        return false;
    }
}
