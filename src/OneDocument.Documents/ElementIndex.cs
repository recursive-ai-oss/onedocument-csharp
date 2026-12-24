using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Documents;

internal static class ElementIndex
{
    // The children of a notes or comments part by id, for one conversion that looks many of them up: the first child with an id
    // wins, as a search from the start would have it. The part must keep its ids while the table is in use.
    public static Dictionary<TKey, MarkupNode> FirstById<TKey>(MarkupNode root, Func<MarkupNode, (bool Takes, TKey Id)> read)
        where TKey : notnull
    {
        var map = new Dictionary<TKey, MarkupNode>();
        if (!root.IsNull)
        {
            foreach (MarkupNode n in root.ChildElements)
            {
                (bool takes, TKey id) = read(n);
                if (takes)
                {
                    map.TryAdd(id, n);
                }
            }
        }

        return map;
    }
}
