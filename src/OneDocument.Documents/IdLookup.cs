using System.Linq;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Schema;

namespace RecursiveAI.OneDocument.Documents;

// Finds notes and comments by id without reading every one of them at each call. An id is an attribute that the markup can change,
// so what is remembered holds only until the next edit of the part. The first search after an edit walks the list, so that a
// caller who edits between searches pays nothing for a table it would not use again. Safe for threads that only read: a table is
// never changed once another thread can see it.
internal sealed class IdLookup<T>(Func<T, long> idOf)
    where T : class
{
    private volatile Table? _table;
    private volatile Table? _walked;

    public T? Find(List<T> items, MarkupRef part, long id)
    {
        if (!part.IsValid)
        {
            return items.FirstOrDefault(x => idOf(x) == id);
        }

        int edits = part.Node.Document!.EditCount;
        Table? table = _table;
        if (table is null || table.Edits != edits)
        {
            if (_walked?.Edits != edits)
            {
                _walked = new Table(edits, null);
                return items.FirstOrDefault(x => idOf(x) == id);
            }

            var first = new Dictionary<long, T>(items.Count);
            foreach (T item in items)
            {
                first.TryAdd(idOf(item), item);
            }

            _table = table = new Table(edits, first);
        }

        return table.First!.GetValueOrDefault(id);
    }

    // The list changed: an item can be added or taken without an edit of the part that follows it.
    public void Forget() => _table = _walked = null;

    private sealed record Table(int Edits, Dictionary<long, T>? First);
}
