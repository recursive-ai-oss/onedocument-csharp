using System.Linq;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Inspection;

/// <summary>
/// The package under inspection, with what a provider needs to read it: the parts, their relationships, parsed markup (parsed once and
/// shared) and the way to report findings. Providers hold no state of their own, so one provider serves any number of sessions.
/// </summary>
public class InspectionSession
{
    /// <summary>Tells whether a namespace URI is the relationships namespace, in its Transitional or Strict spelling (ECMA-376 Part 1 §22.8).</summary>
    /// <param name="uri">The namespace URI.</param>
    /// <returns>True when attributes in it hold relationship ids.</returns>
    public static bool IsRelationshipNamespace(string uri) =>
        uri.Contains("/officeDocument/", StringComparison.Ordinal) && uri.EndsWith("/relationships", StringComparison.Ordinal);

    private readonly Dictionary<string, MarkupDocument?> _markup = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<InspectionFinding> _findings = [];
    private readonly List<string> _tips = [];
    private readonly List<string> _notes = [];

    internal InspectionSession(IOpcPackage package, OfficeFormat format, OfficeKind kind, OpenContext context, string? mainPartName)
    {
        Package = package;
        Format = format;
        Kind = kind;
        Context = context;
        MainPartName = mainPartName;
    }

    /// <summary>Gets the package.</summary>
    public IOpcPackage Package { get; }

    /// <summary>Gets the OOXML format of the package.</summary>
    public OfficeFormat Format { get; }

    /// <summary>Gets the kind of document.</summary>
    public OfficeKind Kind { get; }

    /// <summary>Gets the limits and defect sink the package was opened with.</summary>
    public OpenContext Context { get; }

    /// <summary>Gets the name of the main part (<c>/word/document.xml</c>), or null when the package has none.</summary>
    public string? MainPartName { get; }

    internal IReadOnlyList<InspectionFinding> Findings => _findings;

    internal IReadOnlyList<string> Tips => _tips;

    internal IReadOnlyList<string> Notes => _notes;

    private readonly HashSet<string> _unreadable = new(StringComparer.OrdinalIgnoreCase);

    internal IReadOnlyCollection<string> UnreadableParts => _unreadable;

    /// <summary>Adds a finding.</summary>
    /// <param name="category">The category.</param>
    /// <param name="location">Where it is.</param>
    /// <param name="description">What it is.</param>
    /// <param name="count">How many items it stands for; values below 1 are raised to 1.</param>
    /// <param name="detail">The value itself, where short and useful.</param>
    public void Add(InspectionCategory category, string location, string description, int count = 1, string? detail = null) =>
        _findings.Add(new InspectionFinding(category, location, description, Math.Max(1, count), detail));

    /// <summary>Adds a tip.</summary>
    /// <param name="text">The tip.</param>
    public void Tip(string text) => _tips.Add(text);

    /// <summary>Adds a note about the inspection.</summary>
    /// <param name="text">The note.</param>
    public void Note(string text) => _notes.Add(text);

    /// <summary>Finds the parts whose content type matches.</summary>
    /// <param name="match">The test on the content type.</param>
    /// <returns>The parts, in package order.</returns>
    public List<IPackagePart> PartsWhere(Func<string, bool> match)
    {
        var list = new List<IPackagePart>();
        foreach (IPackagePart p in Package.Parts)
        {
            if (match(p.ContentType))
            {
                list.Add(p);
            }
        }

        return list;
    }

    /// <summary>Finds the parts whose name matches.</summary>
    /// <param name="match">The test on the part name.</param>
    /// <returns>The parts, in package order.</returns>
    public List<IPackagePart> PartsNamed(Func<string, bool> match)
    {
        var list = new List<IPackagePart>();
        foreach (IPackagePart p in Package.Parts)
        {
            if (match(p.Name))
            {
                list.Add(p);
            }
        }

        return list;
    }

    /// <summary>Gets the relationships of a part or, for null, of the package, whose type ends with a segment (<c>/comments</c>).</summary>
    /// <param name="source">The owner part name, or null for the package.</param>
    /// <param name="typeSuffix">The end of the relationship type.</param>
    /// <returns>The matching relationships.</returns>
    public List<Relationship> RelationshipsOf(string? source, string typeSuffix)
    {
        var list = new List<Relationship>();
        foreach (Relationship r in Package.GetRelationships(source))
        {
            if (r.Type.EndsWith(typeSuffix, StringComparison.OrdinalIgnoreCase))
            {
                list.Add(r);
            }
        }

        return list;
    }

    /// <summary>Resolves an internal relationship to the part it targets.</summary>
    /// <param name="source">The owner part name, or null for the package.</param>
    /// <param name="relationship">The relationship.</param>
    /// <returns>The part, or null when the target is external or missing.</returns>
    public IPackagePart? Target(string? source, Relationship relationship) =>
        OpcPackage.TryResolveTarget(source, relationship, out PartUri uri) ? Package.FindPart(uri.Value) : null;

    /// <summary>Gets the parts a part targets through relationships of a type.</summary>
    /// <param name="source">The owner part name, or null for the package.</param>
    /// <param name="typeSuffix">The end of the relationship type.</param>
    /// <returns>The target parts that exist.</returns>
    public List<IPackagePart> TargetsOf(string? source, string typeSuffix)
    {
        var list = new List<IPackagePart>();
        foreach (Relationship r in RelationshipsOf(source, typeSuffix))
        {
            IPackagePart? t = Target(source, r);
            if (t is not null)
            {
                list.Add(t);
            }
        }

        return list;
    }

    /// <summary>Gets the parsed markup of a part, parsed once. A part that is not well-formed is noted and gives null.</summary>
    /// <param name="part">The part.</param>
    /// <returns>The markup, or null.</returns>
    public MarkupDocument? Markup(IPackagePart part)
    {
        if (_markup.TryGetValue(part.Name, out MarkupDocument? cached))
        {
            return cached;
        }

        MarkupDocument? doc = null;
        try
        {
            doc = MarkupDocument.Parse(part.GetBytes(), Context, part.Name);
        }
        catch (OfficeException ex)
        {
            if (_unreadable.Add(part.Name))
            {
                _notes.Add(part.Name + " could not be read as XML: " + ex.Defect.Code);
            }
        }

        _markup[part.Name] = doc;
        return doc;
    }

    /// <summary>Gets the parsed markup of a part by name.</summary>
    /// <param name="name">The part name.</param>
    /// <returns>The markup, or null when the part is missing or not well-formed.</returns>
    public MarkupDocument? Markup(string name)
    {
        IPackagePart? p = Package.FindPart(name);
        return p is null ? null : Markup(p);
    }

    /// <summary>
    /// Lists the parts that no chain of relationships from the package reaches. Office never reads such a part and drops it on the next
    /// save, but its bytes stay in the file, so it can hold anything a category would otherwise find.
    /// </summary>
    /// <returns>The part names, in package order; empty when the package has no main part to start from.</returns>
    internal List<string> UnreachableParts()
    {
        var result = new List<string>();
        if (MainPartName is null)
        {
            return result;
        }

        // ECMA-376 Part 2 §9.3: a part belongs to the package's content through relationships; the package's own relationships are the roots.
        var reached = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var queue = new Queue<string>();
        foreach (Relationship r in Package.GetRelationships(null))
        {
            if (OpcPackage.TryResolveTarget(null, r, out PartUri t) && reached.Add(t.Value))
            {
                queue.Enqueue(t.Value);
            }
        }

        while (queue.Count > 0)
        {
            string name = queue.Dequeue();
            foreach (Relationship r in Package.GetRelationships(name))
            {
                if (OpcPackage.TryResolveTarget(name, r, out PartUri t) && reached.Add(t.Value))
                {
                    queue.Enqueue(t.Value);
                }
            }
        }

        foreach (IPackagePart p in Package.Parts)
        {
            if (!reached.Contains(p.Name))
            {
                result.Add(p.Name);
            }
        }

        return result;
    }

    // Parts that no category looks into although they stay in the file: those that only a relationship of an unknown type leads to
    // (or a part reached that way), and those a known relationship names whose declared type hides what they are from the categories.
    internal List<(string Name, string Why)> UncheckedParts()
    {
        var result = new List<(string, string)>();
        if (MainPartName is null)
        {
            return result;
        }

        var known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var mislabelled = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var queue = new Queue<string?>();
        queue.Enqueue(null);
        while (queue.Count > 0)
        {
            string? source = queue.Dequeue();
            foreach (Relationship r in Package.GetRelationships(source))
            {
                if (!RelationshipTypes.IsKnown(r.Type) || !OpcPackage.TryResolveTarget(source, r, out PartUri t))
                {
                    continue;
                }

                if (RelationshipTypes.NeedsContentType(r.Type) && Package.FindPart(t.Value) is { ContentType: "application/xml" or "text/xml" })
                {
                    mislabelled.Add(t.Value);
                }

                if (known.Add(t.Value))
                {
                    queue.Enqueue(t.Value);
                }
            }
        }

        var orphans = new HashSet<string>(UnreachableParts(), StringComparer.OrdinalIgnoreCase);
        foreach (IPackagePart p in Package.Parts)
        {
            if (!known.Contains(p.Name) && !orphans.Contains(p.Name))
            {
                result.Add((p.Name, "only a relationship of an unknown type leads to it."));
            }
            else if (mislabelled.Contains(p.Name))
            {
                result.Add((p.Name, "its content type (" + p.ContentType + ") does not say what it is."));
            }
        }

        return result;
    }

    // Relationships that nothing in their source uses but that still name something: removed content leaves behind the address of its
    // hyperlink, its picture, chart or diagram, and a sheet or slide may never have been listed. Only relationships that are used by
    // id count here; the others (styles, theme, comments and the like) are found by their type and always stay.
    internal List<(string? Source, Relationship Relationship)> UnusedRelationships()
    {
        var unused = new List<(string?, Relationship)>();
        foreach (Relationship r in Package.GetRelationships(null))
        {
            if (r.TargetMode == RelationshipTargetMode.External && IsUsedById(null, r))
            {
                unused.Add((null, r));
            }
        }

        foreach (IPackagePart p in Package.Parts.ToList())
        {
            List<Relationship> candidates = [.. Package.GetRelationships(p.Name).Where(r => r.TargetMode == RelationshipTargetMode.External || IsUsedById(p, r))];
            if (candidates.Count == 0 || !(p.ContentType.Contains("xml", StringComparison.OrdinalIgnoreCase) || p.ContentType.Contains("vml", StringComparison.OrdinalIgnoreCase))
                || Markup(p) is not { } doc)
            {
                continue;
            }

            var ids = new HashSet<string>(candidates.Select(r => r.Id), StringComparer.Ordinal);
            RemoveNamed(doc, ids);

            // [MS-ODRAWXML] §2.3.1 (dataModelExt): the stored drawing of a diagram is named by the diagram's data part, not by the part
            // that holds the relationship, so it lives exactly as long as a data part in use names it.
            if (candidates.Any(r => TypeName(r) == "diagramDrawing"))
            {
                foreach (Relationship data in Package.GetRelationships(p.Name).Where(r => TypeName(r) == "diagramData" && !ids.Contains(r.Id)))
                {
                    if (Target(p.Name, data) is { } part && Markup(part) is { } model)
                    {
                        RemoveNamed(model, ids);
                    }
                }
            }

            unused.AddRange(candidates.Where(r => ids.Contains(r.Id)).Select(r => ((string?)p.Name, r)));
        }

        return unused;
    }

    // Any attribute that equals an id counts as a use: some vocabularies name a relationship outside its namespace.
    private static void RemoveNamed(MarkupDocument doc, HashSet<string> ids)
    {
        foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
        {
            foreach (MarkupAttributeRef a in e.Attributes)
            {
                if (!a.IsNamespaceDeclaration)
                {
                    ids.Remove(a.Value);
                }
            }
        }
    }

    private static string TypeName(Relationship r) => r.Type[(r.Type.LastIndexOf('/') + 1)..];

    private bool IsUsedById(IPackagePart? source, Relationship r)
    {
        bool main = source is not null && string.Equals(source.Name, MainPartName, StringComparison.OrdinalIgnoreCase);
        string from = source?.ContentType ?? string.Empty;
        return TypeName(r) switch
        {
            "hyperlink" or "image" or "oleObject" or "package" or "video" or "audio" or "media" or "frame" or "subDocument" or "aFChunk" or "attachedTemplate" => true,
            "chart" or "chartEx" or "chartUserShapes" or "diagramData" or "diagramLayout" or "diagramQuickStyle" or "diagramColors" or "diagramDrawing" => true,
            "header" or "footer" or "drawing" or "table" or "tags" => true,
            "vmlDrawing" => from.EndsWith("sheet+xml", StringComparison.OrdinalIgnoreCase),
            "worksheet" or "chartsheet" or "dialogsheet" or "xlMacrosheet" or "xlIntlMacrosheet" => main,
            "slide" => main || from.EndsWith("presentationml.slide+xml", StringComparison.OrdinalIgnoreCase),
            "customXml" => source is not null && Target(source.Name, r)?.ContentType == "application/inkml+xml",
            _ => false,
        };
    }

    // Footnotes, endnotes and comments are entries of one shared part, referred to by number from the text. An entry nothing refers to
    // is never shown, and its words are still in the file.
    internal List<(IPackagePart Part, MarkupNode Entry)> UnreferencedNotes()
    {
        var found = new List<(IPackagePart, MarkupNode)>();
        if (Kind != OfficeKind.Document || MainPartName is null)
        {
            return found;
        }

        var owners = new List<string> { MainPartName };
        owners.AddRange(TargetsOf(MainPartName, "/glossaryDocument").Select(p => p.Name));
        foreach (string owner in owners)
        {
            if (Package.FindPart(owner) is not { } body)
            {
                continue;
            }

            var stories = new List<IPackagePart> { body };
            foreach (string type in (string[])["/header", "/footer", "/footnotes", "/endnotes"])
            {
                stories.AddRange(TargetsOf(owner, type));
            }

            var referenced = new HashSet<(string, string)>();
            bool readable = true;
            foreach (IPackagePart story in stories)
            {
                if (Markup(story) is not { } doc)
                {
                    readable = false;
                    break;
                }

                foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
                {
                    string kind = e.LocalNameString switch
                    {
                        "footnoteReference" => "footnote",
                        "endnoteReference" => "endnote",
                        "commentReference" or "commentRangeStart" or "commentRangeEnd" => "comment",
                        _ => string.Empty,
                    };
                    if (kind.Length > 0 && InspectionXml.Attr(e, "id"u8) is { } id)
                    {
                        referenced.Add((kind, id));
                    }
                }
            }

            if (!readable)
            {
                continue;
            }

            foreach (string type in (string[])["/footnotes", "/endnotes", "/comments"])
            {
                foreach (IPackagePart part in TargetsOf(owner, type))
                {
                    if (Markup(part) is not { } doc)
                    {
                        continue;
                    }

                    foreach (MarkupNode entry in InspectionXml.Children(doc.Root))
                    {
                        // ECMA-376 Part 1 §17.11 (footnotes): the separator entries are found by their type, not referred to from the text.
                        string kind = entry.LocalNameString;
                        if (kind is "footnote" or "endnote" or "comment" && InspectionXml.Attr(entry, "type"u8) is null or "normal"
                            && InspectionXml.Attr(entry, "id"u8) is { } id && !referenced.Contains((kind, id)))
                        {
                            found.Add((part, entry));
                        }
                    }
                }
            }
        }

        return found;
    }

    /// <summary>Forgets every parsed part, after something else changed the package (the hub models write their edits into the package).</summary>
    protected void DropMarkupCache() => _markup.Clear();

    /// <summary>Gets the parts that were parsed through this session, for writing back.</summary>
    internal IEnumerable<KeyValuePair<string, MarkupDocument?>> ParsedParts => _markup;
}

/// <summary>
/// An <see cref="InspectionSession"/> that also edits: removing parts, relationships and markup, and recording what it did. Edits to
/// parsed markup are written back when the session is flushed; parts a provider does not touch stay byte-identical.
/// </summary>
public sealed class SanitizeSession : InspectionSession
{
    private readonly HashSet<InspectionCategory> _selected;
    private readonly List<RemovedItem> _removed = [];
    private readonly List<NotRemovedItem> _notRemoved = [];
    private readonly HashSet<string> _pruneCandidates = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _dirty = new(StringComparer.OrdinalIgnoreCase);
    private int _unusedRemoved;
    private int _notesRemoved;

    internal int UnreferencedNotesRemoved => _notesRemoved;

    internal int UnusedRelationshipsRemoved => _unusedRemoved;

    internal SanitizeSession(IOpcPackage package, OfficeFormat format, OfficeKind kind, OpenContext context, string? mainPartName, IEnumerable<InspectionCategory> selected)
        : base(package, format, kind, context, mainPartName)
    {
        _selected = [.. selected];
    }

    internal IReadOnlyList<RemovedItem> RemovedItems => _removed;

    internal IReadOnlyList<NotRemovedItem> NotRemovedItems => _notRemoved;

    /// <summary>Tells whether the caller asked for a category to be removed.</summary>
    /// <param name="category">The category.</param>
    /// <returns>True when selected.</returns>
    public bool Selected(InspectionCategory category) => _selected.Contains(category);

    /// <summary>Records that something was removed.</summary>
    /// <param name="category">The category.</param>
    /// <param name="location">Where it was.</param>
    /// <param name="description">What it was.</param>
    /// <param name="count">How many items.</param>
    public void Removed(InspectionCategory category, string location, string description, int count = 1) =>
        _removed.Add(new RemovedItem(category, location, description, Math.Max(1, count)));

    /// <summary>Records that something in a selected category stays, and why.</summary>
    /// <param name="category">The category.</param>
    /// <param name="code">A <c>sanitize.*</c> code.</param>
    /// <param name="location">Where it is.</param>
    /// <param name="reason">Why it stays.</param>
    public void NotRemoved(InspectionCategory category, string code, string location, string reason) =>
        _notRemoved.Add(new NotRemovedItem(category, code, location, reason));

    /// <summary>Marks a part's parsed markup as edited, so that it is written back on flush.</summary>
    /// <param name="partName">The part name.</param>
    public void MarkEdited(string partName) => _dirty.Add(partName);

    /// <summary>Gets a part's markup for editing. It is written back when flushed.</summary>
    /// <param name="part">The part.</param>
    /// <returns>The markup, or null when the part is not well-formed XML.</returns>
    public MarkupDocument? Edit(IPackagePart part)
    {
        MarkupDocument? doc = Markup(part);
        if (doc is not null)
        {
            _dirty.Add(part.Name);
        }

        return doc;
    }

    /// <summary>
    /// Removes a part and queues the parts it pointed at to be removed too if nothing else points at them. Relationships from other parts
    /// that target it are not changed here: use <see cref="Unlink"/> for those.
    /// </summary>
    /// <param name="name">The part name.</param>
    /// <returns>True when the part existed.</returns>
    public bool RemovePart(string name)
    {
        foreach (Relationship r in Package.GetRelationships(name))
        {
            if (OpcPackage.TryResolveTarget(name, r, out PartUri t))
            {
                _pruneCandidates.Add(t.Value);
            }
        }

        _dirty.Remove(name);
        return Package.RemovePart(name);
    }

    /// <summary>
    /// Removes relationships of a part (or of the package, for null) and the markup in the source part that uses their ids, then queues
    /// their targets to be removed if nothing else points at them.
    /// </summary>
    /// <param name="source">The owner part name, or null for the package.</param>
    /// <param name="relationshipIds">The ids to remove.</param>
    /// <returns>The number of markup elements removed from the source part.</returns>
    public int Unlink(string? source, IReadOnlyCollection<string> relationshipIds)
    {
        if (relationshipIds.Count == 0)
        {
            return 0;
        }

        var keep = new List<Relationship>();
        foreach (Relationship r in Package.GetRelationships(source))
        {
            if (relationshipIds.Contains(r.Id))
            {
                if (OpcPackage.TryResolveTarget(source, r, out PartUri t))
                {
                    _pruneCandidates.Add(t.Value);
                }
            }
            else
            {
                keep.Add(r);
            }
        }

        Package.SetRelationships(source, keep);
        int removed = 0;
        IPackagePart? part = source is null ? null : Package.FindPart(source);
        if (part is not null && part.ContentType.Contains("xml", StringComparison.OrdinalIgnoreCase))
        {
            MarkupDocument? doc = Edit(part);
            if (doc is not null)
            {
                removed = RemoveReferences(doc, relationshipIds);
            }
        }

        return removed;
    }

    /// <summary>Removes the relationships of a part that target a given part, and the markup that uses them.</summary>
    /// <param name="source">The owner part name, or null for the package.</param>
    /// <param name="targetName">The target part name.</param>
    /// <returns>The ids removed.</returns>
    public List<string> UnlinkTarget(string? source, string targetName)
    {
        var ids = new List<string>();
        foreach (Relationship r in Package.GetRelationships(source))
        {
            if (OpcPackage.TryResolveTarget(source, r, out PartUri t) && string.Equals(t.Value, targetName, StringComparison.OrdinalIgnoreCase))
            {
                ids.Add(r.Id);
            }
        }

        Unlink(source, ids);
        return ids;
    }

    /// <summary>Removes a part, the relationships of every other part (and of the package) that target it, and the markup that uses them.</summary>
    /// <param name="name">The part name.</param>
    /// <returns>True when the part existed.</returns>
    public bool RemoveEverywhere(string name)
    {
        foreach (string? owner in OwnersOf(name))
        {
            UnlinkTarget(owner, name);
        }

        return RemovePart(name);
    }

    // RemoveEverywhere for many parts, looking at each relationship of the package once rather than once for every part removed.
    internal void RemoveAllEverywhere(IReadOnlyList<string> names)
    {
        var targets = new HashSet<string>(names, StringComparer.OrdinalIgnoreCase);
        foreach (string? owner in Package.Parts.Select(static p => (string?)p.Name).Prepend(null).ToList())
        {
            // A part that is going needs no edit; removing it queues what it pointed at.
            if (owner is not null && targets.Contains(owner))
            {
                continue;
            }

            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (Relationship r in Package.GetRelationships(owner))
            {
                if (OpcPackage.TryResolveTarget(owner, r, out PartUri t) && targets.Contains(t.Value))
                {
                    ids.Add(r.Id);
                }
            }

            Unlink(owner, ids);
        }

        foreach (string name in names)
        {
            RemovePart(name);
        }
    }

    /// <summary>
    /// Removes an element of a part together with the relationships only it used: the ids found in its subtree that nothing else in the part
    /// uses any more are unlinked.
    /// </summary>
    /// <param name="partName">The part the element is in.</param>
    /// <param name="element">The element; it must belong to markup obtained from this session.</param>
    public void RemoveSubtree(string partName, MarkupNode element)
    {
        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (MarkupNode e in InspectionXml.Descendants(element).Prepend(element))
        {
            foreach (MarkupAttributeRef a in e.Attributes)
            {
                if (!a.IsNamespaceDeclaration && a.Prefix.Length > 0 && IsRelationshipNamespace(a.NamespaceUri))
                {
                    ids.Add(a.Value);
                }
            }
        }

        MarkupDocument? doc = element.Document;
        InspectionXml.RemoveWithWrappers(element);
        MarkEdited(partName);
        if (ids.Count == 0 || doc is null)
        {
            return;
        }

        foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
        {
            foreach (MarkupAttributeRef a in e.Attributes)
            {
                if (!a.IsNamespaceDeclaration && a.Prefix.Length > 0 && IsRelationshipNamespace(a.NamespaceUri))
                {
                    ids.Remove(a.Value);
                }
            }
        }

        var keep = new List<Relationship>();
        foreach (Relationship r in Package.GetRelationships(partName))
        {
            if (ids.Contains(r.Id))
            {
                if (OpcPackage.TryResolveTarget(partName, r, out PartUri t))
                {
                    _pruneCandidates.Add(t.Value);
                }
            }
            else
            {
                keep.Add(r);
            }
        }

        if (keep.Count != Package.GetRelationships(partName).Count)
        {
            Package.SetRelationships(partName, keep);
        }
    }

    /// <summary>Finds every part with an internal relationship to a part.</summary>
    /// <param name="targetName">The target part name.</param>
    /// <returns>The owners: part names, with null standing for the package.</returns>
    public List<string?> OwnersOf(string targetName)
    {
        var owners = new List<string?>();
        foreach (Relationship r in Package.GetRelationships(null))
        {
            if (OpcPackage.TryResolveTarget(null, r, out PartUri t) && string.Equals(t.Value, targetName, StringComparison.OrdinalIgnoreCase))
            {
                owners.Add(null);
                break;
            }
        }

        foreach (IPackagePart p in Package.Parts)
        {
            foreach (Relationship r in Package.GetRelationships(p.Name))
            {
                if (OpcPackage.TryResolveTarget(p.Name, r, out PartUri t) && string.Equals(t.Value, targetName, StringComparison.OrdinalIgnoreCase))
                {
                    owners.Add(p.Name);
                    break;
                }
            }
        }

        return owners;
    }

    /// <summary>Writes the markup that was edited back into its parts and forgets the parsed copies, so that a hub model reading the package sees the edits.</summary>
    public void Flush()
    {
        foreach (KeyValuePair<string, MarkupDocument?> kv in ParsedParts.ToList())
        {
            if (kv.Value is not null && _dirty.Contains(kv.Key) && kv.Value.IsModified)
            {
                IPackagePart? p = Package.FindPart(kv.Key);
                p?.SetBytes(kv.Value.ToArray());
            }
        }

        _dirty.Clear();
        DropMarkupCache();
    }

    /// <summary>
    /// Removes the parts that only removed parts pointed at, repeatedly, then the parts nothing points at, and writes edited markup back.
    /// </summary>
    /// <returns>The names of the parts that no relationship reached (they were not reached before sanitising either).</returns>
    internal List<string> Finish()
    {
        Flush();

        // Entries of shared parts go first: what only they referred to is then unused too.
        foreach ((IPackagePart part, MarkupNode entry) in UnreferencedNotes())
        {
            MarkEdited(part.Name);
            entry.Remove();
            _notesRemoved++;
        }

        Flush();
        foreach (IGrouping<string?, (string? Source, Relationship Relationship)> owner in UnusedRelationships().GroupBy(u => u.Source).ToList())
        {
            var ids = new HashSet<string>(owner.Select(u => u.Relationship.Id), StringComparer.Ordinal);
            foreach ((string? _, Relationship r) in owner)
            {
                if (r.TargetMode != RelationshipTargetMode.External && OpcPackage.TryResolveTarget(owner.Key, r, out PartUri t))
                {
                    _pruneCandidates.Add(t.Value);
                }
            }

            Package.SetRelationships(owner.Key, [.. Package.GetRelationships(owner.Key).Where(r => !ids.Contains(r.Id))]);
            _unusedRemoved += ids.Count;
        }

        DropMarkupCache();
        var queue = new Queue<string>(_pruneCandidates);
        _pruneCandidates.Clear();
        var referenced = ReferencedTargets();
        while (queue.Count > 0)
        {
            string name = queue.Dequeue();
            IPackagePart? part = Package.FindPart(name);
            if (part is null || referenced.Contains(name) || IsRoot(name))
            {
                continue;
            }

            foreach (Relationship r in Package.GetRelationships(name))
            {
                if (OpcPackage.TryResolveTarget(name, r, out PartUri t))
                {
                    queue.Enqueue(t.Value);
                }
            }

            Package.RemovePart(name);
            referenced = ReferencedTargets();
        }

        List<string> orphans = UnreachableParts();
        foreach (string name in orphans)
        {
            Package.RemovePart(name);
        }

        return orphans;
    }

    private bool IsRoot(string name) => string.Equals(name, MainPartName, StringComparison.OrdinalIgnoreCase);

    private HashSet<string> ReferencedTargets()
    {
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (Relationship r in Package.GetRelationships(null))
        {
            if (OpcPackage.TryResolveTarget(null, r, out PartUri t))
            {
                set.Add(t.Value);
            }
        }

        foreach (IPackagePart p in Package.Parts)
        {
            foreach (Relationship r in Package.GetRelationships(p.Name))
            {
                if (OpcPackage.TryResolveTarget(p.Name, r, out PartUri t))
                {
                    set.Add(t.Value);
                }
            }
        }

        return set;
    }

    // ECMA-376 Part 1 §22.8 (relationships namespace): an attribute in it holds a relationship id of its element's part. Removing the
    // relationship leaves the attribute dangling, which Office repairs, so the element that carries it goes too. A few elements carry
    // the id as an optional attribute of something that must stay (the worksheet's page setup); those lose only the attribute.
    private static int RemoveReferences(MarkupDocument doc, IReadOnlyCollection<string> ids)
    {
        int removed = 0;
        foreach (MarkupNode e in InspectionXml.Descendants(doc.DocumentNode))
        {
            string? hit = null;
            byte[]? rawName = null;
            foreach (MarkupAttributeRef a in e.Attributes)
            {
                if (!a.IsNamespaceDeclaration && a.Prefix.Length > 0 && IsRelationshipNamespace(a.NamespaceUri) && ids.Contains(a.Value))
                {
                    hit = a.Value;
                    rawName = a.RawName.ToArray();
                    break;
                }
            }

            if (hit is null)
            {
                continue;
            }

            if (e.LocalName.SequenceEqual("pageSetup"u8))
            {
                e.RemoveAttribute(System.Text.Encoding.UTF8.GetString(rawName!));
            }
            else
            {
                InspectionXml.RemoveWithWrappers(e);
            }

            removed++;
        }

        return removed;
    }
}
