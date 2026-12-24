using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Schema;

namespace RecursiveAI.OneDocument.Documents.Numbering;

public sealed partial class NumberingDefinitions
{
    // The numbering part by id. Every numbered paragraph asks for its instance and its definition, so the part is read once, and
    // again only after an edit of it.
    private readonly Lock _indexGate = new();
    private PartIndex? _index;

    private sealed class PartIndex
    {
        public MarkupDocument? Part;
        public int EditCount;
        public readonly Dictionary<long, MarkupRef> Instances = [];
        public readonly Dictionary<long, MarkupRef> Abstracts = [];
        public readonly Dictionary<long, (MarkupRef? Level, long? Start)[]> Overrides = []; // by numId, for the nine levels
    }

    // The index of the part as it is now. Call with the gate held.
    private PartIndex Index()
    {
        MarkupDocument? part = _markup.IsValid ? _markup.Node.Document : null;
        int edits = part?.EditCount ?? 0;
        if (_index is { } known && ReferenceEquals(known.Part, part) && known.EditCount == edits)
        {
            return known;
        }

        var index = new PartIndex { Part = part, EditCount = edits };
        foreach (MarkupRef e in Wml.Elements(_markup))
        {
            if (Wml.Is(e, "num"u8))
            {
                if (Wml.Long(Wml.Attr(e, "numId")) is { } id)
                {
                    index.Instances.TryAdd(id, e);
                }
            }
            else if (Wml.Is(e, "abstractNum"u8) && Wml.Long(Wml.Attr(e, "abstractNumId")) is { } id)
            {
                index.Abstracts.TryAdd(id, e);
            }
        }

        return _index = index;
    }

    // The replacement level and start override an instance gives one level; when a file repeats a level the first of each wins.
    private (MarkupRef? Level, long? Start) OverrideOf(long numId, NumberingInstance instance, int level)
    {
        lock (_indexGate)
        {
            PartIndex index = Index();
            if (!index.Overrides.TryGetValue(numId, out (MarkupRef? Level, long? Start)[]? levels))
            {
                index.Overrides[numId] = levels = new (MarkupRef?, long?)[9];
                foreach ((int l, MarkupRef? replacement, long? start) in instance.Overrides)
                {
                    levels[l].Level ??= replacement;
                    levels[l].Start ??= start;
                }
            }

            return levels[level];
        }
    }
}
