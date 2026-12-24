namespace RecursiveAI.OneDocument.Rendering.Spreadsheets;

// What was last asked for, up to a total weight: the least recently used goes first.
internal sealed class RecentlyUsed<TKey, TValue>(long capacity)
    where TKey : notnull
{
    private readonly Dictionary<TKey, LinkedListNode<(TKey Key, TValue Value, long Weight)>> _nodes = [];
    private readonly LinkedList<(TKey Key, TValue Value, long Weight)> _order = new();

    public long Weight { get; private set; }

    public bool TryGet(TKey key, out TValue value)
    {
        if (!_nodes.TryGetValue(key, out LinkedListNode<(TKey Key, TValue Value, long Weight)>? node))
        {
            value = default!;
            return false;
        }

        _order.Remove(node);
        _order.AddFirst(node);
        value = node.Value.Value;
        return true;
    }

    // The key must not be kept already.
    public void Add(TKey key, TValue value, long weight)
    {
        if (weight > capacity)
        {
            return;
        }

        while (Weight + weight > capacity && _order.Last is { } last)
        {
            Weight -= last.Value.Weight;
            _nodes.Remove(last.Value.Key);
            _order.RemoveLast();
        }

        _nodes.Add(key, _order.AddFirst((key, value, weight)));
        Weight += weight;
    }
}
