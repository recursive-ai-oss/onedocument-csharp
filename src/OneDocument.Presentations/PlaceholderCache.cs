namespace RecursiveAI.OneDocument.Presentations;

// The placeholders of the layouts and masters that other parts inherit from, each indexed once. It holds shapes as they are now,
// so it lives only as long as something that does not edit the presentation, such as one rendering.
internal sealed class PlaceholderCache
{
    // What a part inherits from, found once: finding it walks the part's relationships.
    private readonly Dictionary<PresentationPart, PlaceholderMatcher?> _parents = [];

    // Each layout, master or notes master, indexed once however many parts inherit from it.
    private readonly Dictionary<PresentationPart, PlaceholderMatcher> _indexed = [];

    /// <summary>The number of layouts and masters whose shapes were read to index their placeholders.</summary>
    public int PartsRead => _indexed.Count;

    public Shape? Parent(Shape shape, PlaceholderInfo placeholder)
    {
        PresentationPart part = shape.Part;
        if (!_parents.TryGetValue(part, out PlaceholderMatcher? matcher))
        {
            if (PlaceholderMatcher.ParentOf(part) is { } parent && !_indexed.TryGetValue(parent, out matcher))
            {
                _indexed[parent] = matcher = new PlaceholderMatcher(parent);
            }

            _parents[part] = matcher;
        }

        return matcher?.Match(placeholder);
    }
}

// Finds, among the placeholders of one layout, master or notes master, the one a placeholder of a part below it inherits from.
internal sealed class PlaceholderMatcher
{
    private readonly PresentationPart _parent;

    // The first shape in document order for each thing a match can ask for.
    private readonly Dictionary<(Key Key, string Type, int Index), Shape> _first = [];

    public PlaceholderMatcher(PresentationPart parent)
    {
        _parent = parent;
        foreach (Shape shape in parent.AllShapes())
        {
            if (shape.Placeholder is not { } info)
            {
                continue;
            }

            switch (parent)
            {
                case SlideLayout:
                    _first.TryAdd((Key.Index, string.Empty, info.Index), shape);
                    _first.TryAdd((Key.TypeAndIndex, SameType(info.Type), info.Index), shape);
                    _first.TryAdd((Key.Type, SameType(info.Type), 0), shape);
                    break;
                case SlideMaster:
                    _first.TryAdd((Key.Type, MasterRole(info.Type), 0), shape);
                    break;
                default:
                    _first.TryAdd((Key.TypeAndIndex, info.Type, info.Index), shape);
                    _first.TryAdd((Key.Type, info.Type, 0), shape);
                    break;
            }
        }
    }

    private enum Key
    {
        Index,
        TypeAndIndex,
        Type,
    }

    public static PresentationPart? ParentOf(PresentationPart part) => part switch
    {
        Slide slide => slide.Layout,
        SlideLayout layout => layout.Master,
        NotesSlide notes => notes.NotesMaster,
        _ => null,
    };

    // A master has one placeholder per role: title, body (text and every content type), date, footer, slide number.
    public static string MasterRole(string type) => type switch
    {
        "title" or "ctrTitle" => "title",
        "dt" => "dt",
        "ftr" => "ftr",
        "sldNum" => "sldNum",
        "hdr" => "hdr",
        _ => "body",
    };

    public Shape? Match(PlaceholderInfo ph) => _parent switch
    {
        SlideLayout => MatchSlideToLayout(ph),
        SlideMaster => Find(Key.Type, MasterRole(ph.Type), 0),
        _ => Find(Key.TypeAndIndex, ph.Type, ph.Index) ?? Find(Key.Type, ph.Type, 0),
    };

    // ECMA-376 Part 1 §19.3.1.36: idx ties a placeholder to the one on the layout; the type decides when there is no index.
    private static string SameType(string type) => type == "ctrTitle" ? "title" : type;

    private Shape? MatchSlideToLayout(PlaceholderInfo ph)
    {
        string type = SameType(ph.Type);
        if (ph.Index != 0 && Find(Key.Index, string.Empty, ph.Index) is { } byIndex)
        {
            return ph.HasType ? Find(Key.TypeAndIndex, type, ph.Index) ?? byIndex : byIndex;
        }

        return Find(Key.TypeAndIndex, type, ph.Index) ?? Find(Key.Type, type, 0);
    }

    private Shape? Find(Key key, string type, int index) => _first.GetValueOrDefault((key, type, index));
}
