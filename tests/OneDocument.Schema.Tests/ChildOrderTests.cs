using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Tools.ViewGenerator;

namespace RecursiveAI.OneDocument.Schema.Tests;

/// <summary>
/// Every generated view puts a new child where its content model allows it. For each child of each view, an element holding
/// every other child the model allows beside it, in schema order, gets the child added the way the view's adders add it, and
/// the result must still be in schema order. The content models are read from the pinned schemas and matched here, not taken
/// from the generated ranks.
/// </summary>
public sealed class ChildOrderTests
{
    private const string Picture = "http://schemas.openxmlformats.org/drawingml/2006/picture";

    private delegate MarkupRef AddElement(ref MarkupRef parent, SchemaNamespace ns, ReadOnlySpan<byte> local);

    private sealed record Name(string Ns, string Local);

    [Fact]
    public void EveryAddedChildKeepsTheSchemaOrder()
    {
        var sem = Model();
        var wrong = new List<string>();
        var checkedChildren = 0;
        foreach (var type in sem.TypeList)
        {
            var kind = Enum.Parse<ViewKind>(type.CsKindName);
            var add = Adder(kind);
            var direct = Leaves(type.Content).Where(p => p.WrittenNs is null).Select(p => new Name(p.Ns, p.Local)).ToHashSet();
            Name Of(Particle p) => p.Kind == ParticleKind.Any ? new(Picture, "pic")
                : p.WrittenNs is { } written && direct.Contains(new(p.Ns, p.Local)) ? new(written, p.Local) : new(p.Ns, p.Local);
            var branches = Choices(type.Content).Select(c => c.Items.Count).DefaultIfEmpty(1).Max();
            var seen = new HashSet<string>(StringComparer.Ordinal);

            foreach (var leaf in Leaves(type.Content).Where(p => p.Kind == ParticleKind.Element))
            {
                var name = Of(leaf);
                // Only elements with a slot have an adder.
                if (!type.Slots.Any(s => s.Ns == name.Ns && s.Local == name.Local)) continue;
                for (var other = 0; other < branches; other++)
                {
                    var word = Word(type.Content, leaf, other, Of);
                    Assert.True(Accepts(type.Content, word, Of), $"{type.CsKindName}: the generated example is not in the model: {Show(word)}");
                    var at = word.IndexOf(name);
                    Assert.True(at >= 0, $"{type.CsKindName}: no {name.Local} in {Show(word)}");
                    word.RemoveAt(at);
                    if (!seen.Add(name + "|" + Show(word))) continue;
                    var result = Insert(word, add, name);
                    checkedChildren++;
                    if (!Accepts(type.Content, result, Of)) wrong.Add($"{type.CsKindName} + {name.Local}: {Show(result)}");
                }
            }
        }

        Assert.True(wrong.Count == 0, $"{wrong.Count} insertions out of order:\n" + string.Join('\n', wrong.Take(60)));
        Assert.True(checkedChildren > 9000, "only " + checkedChildren + " insertions checked");
    }

    private static Semantics Model([CallerFilePath] string here = "")
    {
        var root = Path.GetFullPath(Path.Combine(Path.GetDirectoryName(here)!, "..", ".."));
        var schemas = Path.Combine(root, "schemas");
        var library = new Library();
        library.Load(schemas, Library.ReadManifest(Path.Combine(schemas, "views.manifest")));
        var sem = new Semantics(library);
        sem.BuildRoots();
        new Emitter(library, sem, Path.Combine(schemas, "names.manifest")).Emit(); // names the views
        return sem;
    }

    private static AddElement Adder(ViewKind kind)
    {
        var visitor = new ViewType();
        ViewFactory.Dispatch(kind, default, ref visitor);
        return typeof(MarkupRef).GetMethod("AddChildElement", BindingFlags.Instance | BindingFlags.NonPublic)!
            .MakeGenericMethod(visitor.Type!).CreateDelegate<AddElement>();
    }

    private struct ViewType : IViewVisitor
    {
        public Type? Type;

        public void Visit<T>(T view) where T : struct, IElementView<T> => Type = typeof(T);
    }

    private static List<Name> Insert(List<Name> existing, AddElement add, Name child)
    {
        var xml = new StringBuilder("<root>");
        foreach (var (name, i) in existing.Select((n, i) => (n, i)))
            xml.Append(name.Ns.Length == 0 ? $"<{name.Local}/>" : $"<p{i}:{name.Local} xmlns:p{i}=\"{name.Ns}\"/>");
        xml.Append("</root>");
        var document = MarkupDocument.Parse(Encoding.UTF8.GetBytes(xml.ToString()));
        var parent = new MarkupRef(document.Root);
        add(ref parent, SchemaNamespaces.Resolve(child.Ns), Encoding.UTF8.GetBytes(child.Local));
        return document.Root.ChildElements.Select(e => new Name(e.NamespaceUri, e.LocalNameString)).ToList();
    }

    private static string Show(IEnumerable<Name> word) => string.Join(' ', word.Select(n => n.Local));

    private static IEnumerable<Particle> Leaves(Particle p) =>
        p.Kind is ParticleKind.Element or ParticleKind.Any ? [p] : p.Items.SelectMany(Leaves);

    private static IEnumerable<Particle> Choices(Particle p) =>
        p.Items.SelectMany(Choices).Concat(p.Kind == ParticleKind.Choice ? [p] : []);

    /// <summary>
    /// The fullest example holding <paramref name="target"/>: everything optional is there. A choice that may occur once takes
    /// the branch holding the target, or else branch number <paramref name="other"/>; a repeating one takes every branch.
    /// </summary>
    private static List<Name> Word(Particle p, Particle target, int other, Func<Particle, Name> name)
    {
        if (p.Kind is ParticleKind.Element or ParticleKind.Any) return [name(p)];
        var items = p.Items;
        if (p.Kind == ParticleKind.Choice && !p.Repeats && items.Count > 0)
            items = [items.FirstOrDefault(i => Leaves(i).Contains(target)) ?? items[other % items.Count]];
        return items.SelectMany(i => Word(i, target, other, name)).ToList();
    }

    /// <summary>True when the names are in an order the model allows, with anything left out.</summary>
    private static bool Accepts(Particle model, List<Name> word, Func<Particle, Name> name) =>
        Ends(model, [0], word, name).Contains(word.Count);

    private static HashSet<int> Ends(Particle p, HashSet<int> starts, List<Name> word, Func<Particle, Name> name)
    {
        var ends = new HashSet<int>(starts);
        if (p.Kind is ParticleKind.Element or ParticleKind.Any)
            Run([name(p)], p.Repeats);
        // With everything optional, a repeating particle and an xsd:all take their elements in any order.
        else if (p.Repeats || p.Kind == ParticleKind.All)
            Run(Leaves(p).Select(name).ToHashSet(), true);
        else if (p.Kind == ParticleKind.Sequence)
            ends.UnionWith(p.Items.Aggregate(starts, (at, item) => Ends(item, at, word, name)));
        else
            foreach (var item in p.Items) ends.UnionWith(Ends(item, starts, word, name));
        return ends;

        void Run(HashSet<Name> names, bool many)
        {
            foreach (var start in starts)
                for (var i = start; i < word.Count && names.Contains(word[i]); i++)
                {
                    ends.Add(i + 1);
                    if (!many) break;
                }
        }
    }
}
