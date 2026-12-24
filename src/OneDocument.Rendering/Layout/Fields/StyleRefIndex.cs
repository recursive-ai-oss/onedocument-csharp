using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Documents.Styles;

namespace RecursiveAI.OneDocument.Layout;

// Where the paragraphs of each style are, for STYLEREF. A field in a header is evaluated on every page, so the body is read once and
// not searched again for each field. Belongs to one layout pass, during which the document is not edited.
internal sealed class StyleRefIndex(FieldModel model, FieldFacts? facts)
{
    private Dictionary<string, List<int>>? _paragraphStyles;
    private Dictionary<string, List<int>>? _characterStyles;
    private (int Page, int Position)[]? _places; // of each paragraph in facts.ByPage
    private readonly Dictionary<(string Name, bool Character), Matches> _matches = new(NameComparer.Instance);

    // The paragraphs that have the style one name stands for.
    public Matches For(string name, HashSet<string> ids, bool character)
    {
        if (!_matches.TryGetValue((name, character), out Matches? found))
        {
            Dictionary<string, List<int>> byStyle = character ? _characterStyles ??= ByCharacterStyle() : _paragraphStyles ??= ByParagraphStyle();
            var indexes = new List<int>();
            foreach (string id in ids)
            {
                if (byStyle.TryGetValue(id, out List<int>? list))
                {
                    indexes.AddRange(list);
                }
            }

            if (ids.Count > 1)
            {
                indexes = [.. indexes.Distinct().Order()];
            }

            _matches[(name, character)] = found = new Matches(this, [.. indexes]);
        }

        return found;
    }

    private Dictionary<string, List<int>> ByParagraphStyle()
    {
        var byStyle = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < model.Paragraphs.Count; i++)
        {
            if (model.Paragraphs[i].ResolvedProperties.StyleId is { } id)
            {
                Add(byStyle, id, i);
            }
        }

        return byStyle;
    }

    private Dictionary<string, List<int>> ByCharacterStyle()
    {
        var byStyle = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < model.Paragraphs.Count; i++)
        {
            foreach (Run r in model.Paragraphs[i].Runs())
            {
                if (r.StyleId is { } id && r.Text.Length > 0)
                {
                    Add(byStyle, id, i);
                }
            }
        }

        return byStyle;
    }

    private static void Add(Dictionary<string, List<int>> byStyle, string id, int index)
    {
        if (!byStyle.TryGetValue(id, out List<int>? list))
        {
            byStyle[id] = list = [];
        }

        if (list.Count == 0 || list[^1] != index)
        {
            list.Add(index);
        }
    }

    private (int Page, int Position)[] Places()
    {
        var places = new (int Page, int Position)[model.Paragraphs.Count];
        Array.Fill(places, (-1, -1));
        for (int page = 0; page < facts!.ByPage.Length; page++)
        {
            List<int> list = facts.ByPage[page];
            for (int k = 0; k < list.Count; k++)
            {
                places[list[k]] = (page, k);
            }
        }

        return places;
    }

    internal sealed class Matches(StyleRefIndex owner, int[] indexes)
    {
        private (int Page, int Position, int Index)[]? _onPages;

        // The text of the matches already asked for.
        public Dictionary<(int Index, bool Last), string> Texts { get; } = [];

        // The nearest match at or before a paragraph, else the first after it; with `after`, the first after it, else the nearest at
        // or before. -1 when there is none.
        public int InBody(int from, bool after)
        {
            if (indexes.Length == 0)
            {
                return -1;
            }

            int i = Array.BinarySearch(indexes, from + 1);
            i = i < 0 ? ~i : i; // the first match after `from`
            return after ? indexes[i < indexes.Length ? i : i - 1] : indexes[i > 0 ? i - 1 : 0];
        }

        // For a header or footer of a page (from 0): the first match on the page, or the last with `last`; else the last one on the
        // pages before; else the first one on the pages after. -1 when there is none.
        public int OnPage(int page, bool last)
        {
            _onPages ??= Sort();
            int start = FirstFrom(page);
            int end = FirstFrom(page + 1);
            if (start < end)
            {
                return _onPages[last ? end - 1 : start].Index;
            }

            return start > 0 ? _onPages[start - 1].Index : start < _onPages.Length ? _onPages[start].Index : -1;
        }

        private int FirstFrom(int page)
        {
            int low = 0, high = _onPages!.Length;
            while (low < high)
            {
                int mid = (low + high) / 2;
                if (_onPages[mid].Page < page)
                {
                    low = mid + 1;
                }
                else
                {
                    high = mid;
                }
            }

            return low;
        }

        private (int Page, int Position, int Index)[] Sort()
        {
            (int Page, int Position)[] places = owner._places ??= owner.Places();
            var list = new List<(int Page, int Position, int Index)>(indexes.Length);
            foreach (int i in indexes)
            {
                if (places[i].Page >= 0)
                {
                    list.Add((places[i].Page, places[i].Position, i));
                }
            }

            list.Sort();
            return [.. list];
        }
    }

    private sealed class NameComparer : IEqualityComparer<(string Name, bool Character)>
    {
        public static readonly NameComparer Instance = new();

        public bool Equals((string Name, bool Character) x, (string Name, bool Character) y) =>
            x.Character == y.Character && string.Equals(x.Name, y.Name, StringComparison.OrdinalIgnoreCase);

        public int GetHashCode((string Name, bool Character) key) => StringComparer.OrdinalIgnoreCase.GetHashCode(key.Name);
    }
}
