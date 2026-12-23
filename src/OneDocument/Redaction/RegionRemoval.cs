using System.Linq;
using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Redaction;

// What a package stores because of content a region removes, shared by the three kinds.
internal static class RegionRemoval
{
    // [MS-ODRAWXML]: a diagram's stored drawing is not named by the frame on the page. Its relationship belongs to the part
    // that holds the frame and is named by the data part (dataModelExt/@relId), so it has to be followed from there.
    public static HashSet<string> DiagramDrawings(OpcPackage package, string owner, MarkupNode subtree, OfficeLimits limits, out bool hasDiagram)
    {
        var drawings = new HashSet<string>(StringComparer.Ordinal);
        hasDiagram = false;
        if (subtree.IsNull)
        {
            return drawings;
        }

        foreach (MarkupNode ids in RedactionSupport.Descendants(subtree).Prepend(subtree).Where(static e => e.LocalNameString == "relIds"))
        {
            hasDiagram = true;
            if (RedactionSupport.Attr(ids, "dm") is { } dm && RedactionSupport.RelatedPart(package, owner, dm) is { } data
                && RedactionSupport.Load(package, data, limits) is { } doc && !doc.Root.IsNull)
            {
                foreach (MarkupNode ext in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "dataModelExt"))
                {
                    if (ext.GetAttribute("relId") is { } id)
                    {
                        drawings.Add(id);
                    }
                }
            }
        }

        return drawings;
    }

    // Run after diagrams were removed from a part: their stored drawings go with them.
    public static void DropDiagramDrawings(OpcPackage package, string owner, MarkupDocument ownerDoc, HashSet<string> removed, RedactionReport report, OfficeLimits limits)
    {
        HashSet<string> kept = DiagramDrawings(package, owner, ownerDoc.Root, limits, out bool diagramsLeft);
        var drop = new HashSet<string>(StringComparer.Ordinal);
        foreach (Relationship r in package.GetRelationships(owner))
        {
            if (!r.Type.EndsWith("/diagramDrawing", StringComparison.Ordinal) || kept.Contains(r.Id))
            {
                continue;
            }

            if (removed.Contains(r.Id) || !diagramsLeft)
            {
                drop.Add(r.Id);
            }
            else
            {
                report.Unchecked("redaction.unchecked", RedactionSupport.Resolve(package, owner, r) ?? owner, "A diagram was removed, and it cannot be told whether this stored drawing was its own.");
            }
        }

        if (drop.Count > 0)
        {
            package.SetRelationships(owner, [.. package.GetRelationships(owner).Where(r => !drop.Contains(r.Id))]);
            report.Add("region-diagram", owner, drop.Count);
        }
    }

    // Office fills the document's title from its first heading or title shape, and lists titles again in the extended properties.
    public static void DerivedTitles(OpcPackage package, IReadOnlyCollection<string> removed, RedactionReport report, OfficeLimits limits)
    {
        if (removed.Count == 0)
        {
            return;
        }

        bool From(string title)
        {
            string t = title.Trim();
            return t.Length > 0 && removed.Any(r => r.Trim() == t || (t.Length >= 4 && r.Contains(t, StringComparison.Ordinal)));
        }

        foreach (string part in package.Parts.Select(static p => p.Name)
            .Where(static n => n.EndsWith("/docProps/core.xml", StringComparison.OrdinalIgnoreCase) || n.EndsWith("/docProps/app.xml", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            int n = 0;
            foreach (MarkupNode e in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString is "title" or "lpstr" or "lpwstr").ToList())
            {
                if (From(e.InnerText))
                {
                    e.SetText(string.Empty);
                    n++;
                }
            }

            RedactionSupport.Save(package, part, doc);
            report.Add("region-title", part, n);
        }
    }
}
