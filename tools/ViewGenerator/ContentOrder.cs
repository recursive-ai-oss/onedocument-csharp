using System;
using System.Collections.Generic;
using System.Linq;

namespace RecursiveAI.OneDocument.Tools.ViewGenerator;

/// <summary>Turns a content model into one rank per element name, which is all a view needs to place a new child.</summary>
/// <remarks>
/// The model says which place in it may follow which. Where only one direction is possible the first place gets the lower rank
/// (the longest chain of such pairs before it); places that may be filled in either order, or never both, are not constrained.
/// Branches of a choice are therefore ordered inside themselves, and against what surrounds the choice. An element the model
/// names in several places (range markup before and after a table's properties) takes the rank of the first one, and the
/// rank of the furthest one is kept for a child that already stands behind a higher-ranked sibling.
/// </remarks>
internal static class ContentOrder
{
    private static readonly (string Ns, string Local) Wildcard = ("*", "*");

    public static void Assign(TypeDef t)
    {
        var places = new List<Particle>();
        var follows = new HashSet<(int First, int Then)>();
        Visit(t.Content, places, follows);
        // An element written in a second namespace is the same element, unless the model also has it under the first
        // (wps:txbx takes w:txbxContent and then wne:txbxContent): then each keeps its own place.
        var direct = places.Where(p => p.WrittenNs is null).Select(Name).ToHashSet();
        var names = places.Select(p => p.WrittenNs is { } w && direct.Contains(Name(p)) ? (w, p.Local) : Name(p)).ToList();

        var ranks = new int[places.Count];
        var state = new byte[places.Count]; // 0 new, 1 being ranked, 2 ranked
        int Rank(int n)
        {
            if (state[n] == 2) return ranks[n];
            if (state[n] == 1) throw new InvalidOperationException("the content model of " + t.Name + " has no single order for " + places[n].Local);
            state[n] = 1;
            for (var m = 0; m < places.Count; m++)
                if (follows.Contains((m, n)) && !follows.Contains((n, m))) ranks[n] = Math.Max(ranks[n], Rank(m) + 1);
            state[n] = 2;
            return ranks[n];
        }

        var byName = new Dictionary<(string, string), int>();
        for (var i = 0; i < places.Count; i++) byName.TryAdd(names[i], Rank(i));
        var end = byName.Count == 0 ? 0 : byName.Values.Max() + 1;
        foreach (var s in t.Slots) s.Rank = byName.GetValueOrDefault((s.Ns, s.Local), end);
        t.WildcardRank = byName.GetValueOrDefault(Wildcard, end);
        t.Foreign.Clear();
        foreach (var (name, rank) in byName)
            if (name != Wildcard && !t.Slots.Any(s => (s.Ns, s.Local) == name)) t.Foreign.Add((name.Item1, name.Item2, rank));
        t.Later.Clear();
        foreach (var (name, rank) in byName)
        {
            var furthest = Enumerable.Range(0, names.Count).Where(i => names[i] == name).Max(Rank);
            if (name != Wildcard && furthest > rank) t.Later.Add((name.Item1, name.Item2, furthest));
        }
    }

    private static (string Ns, string Local) Name(Particle p) => p.Kind == ParticleKind.Any ? Wildcard : (p.Ns, p.Local);

    /// <summary>Appends the places of a particle in schema order and adds every pair of them that can be filled in that order.</summary>
    private static void Visit(Particle p, List<Particle> places, HashSet<(int, int)> follows)
    {
        var start = places.Count;
        if (p.Kind is ParticleKind.Element or ParticleKind.Any) places.Add(p);
        foreach (var item in p.Items)
        {
            var from = places.Count;
            Visit(item, places, follows);
            if (p.Kind is not (ParticleKind.Sequence or ParticleKind.All)) continue;
            for (var a = start; a < from; a++)
                for (var b = from; b < places.Count; b++)
                {
                    follows.Add((a, b));
                    if (p.Kind == ParticleKind.All) follows.Add((b, a));
                }
        }
        if (p.Repeats)
            for (var a = start; a < places.Count; a++)
                for (var b = start; b < places.Count; b++) follows.Add((a, b));
    }
}
