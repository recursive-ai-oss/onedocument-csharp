using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// Fields store a result that the application rebuilds from the instruction (ECMA-376 Part 1 §17.16). A field whose stored result lost
// text is turned into plain text; a field that can put text together from its instruction cannot be checked, because it is not calculated here.
internal static class FieldText
{
    private sealed class Span
    {
        public List<MarkupNode> Machinery { get; } = [];

        public bool InResult { get; set; }

        public bool Changed { get; set; }

    }

    // Turns every field whose result holds a changed leaf into its plain result. Returns how many.
    public static int Unlink(MarkupNode document, HashSet<MarkupNode> changed)
    {
        var unlink = new List<Span>();
        var simple = new List<MarkupNode>();
        Scan(document, changed, (span, _) =>
        {
            if (span.Changed)
            {
                unlink.Add(span);
            }
        }, (element, holdsChange) =>
        {
            if (holdsChange)
            {
                simple.Add(element);
            }
        });

        var removed = new HashSet<MarkupNode>();
        foreach (MarkupNode node in unlink.SelectMany(static s => s.Machinery))
        {
            if (removed.Add(node))
            {
                node.Remove();
            }
        }

        // Innermost first, so an outer field takes the rewritten content.
        for (int i = 0; i < simple.Count; i++)
        {
            var content = new StringBuilder();
            for (MarkupNode c = simple[i].FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element && c.LocalNameString != "fldData")
                {
                    content.Append(c.OuterXml);
                }
            }

            simple[i].ReplaceWithXml(Encoding.UTF8.GetBytes(content.ToString()));
        }

        return unlink.Count + simple.Count;
    }

    // Where the text a button field shows begins in its instruction (after the field name and the macro or target), or null for other fields.
    public static int? Displayed(string instruction)
    {
        int at = 0;
        for (int word = 0; word < 2; word++)
        {
            while (at < instruction.Length && char.IsWhiteSpace(instruction[at]))
            {
                at++;
            }

            int start = at;
            while (at < instruction.Length && !char.IsWhiteSpace(instruction[at]))
            {
                at++;
            }

            if (word == 0 && !(instruction.AsSpan(start, at - start).Equals("MACROBUTTON", StringComparison.OrdinalIgnoreCase) || instruction.AsSpan(start, at - start).Equals("GOTOBUTTON", StringComparison.OrdinalIgnoreCase)))
            {
                return null;
            }
        }

        while (at < instruction.Length && char.IsWhiteSpace(instruction[at]))
        {
            at++;
        }

        return at < instruction.Length ? at : null;
    }

    // The types of the fields left in a part that could build a match when they are updated.
    public static IReadOnlyList<string> Unchecked(MarkupNode document, RedactionPlan plan) => FieldForecast.Unchecked(document, plan);

    private static void Scan(MarkupNode document, HashSet<MarkupNode>? changed, Action<Span, bool> complex, Action<MarkupNode, bool> simple)
    {
        var open = new List<Span>();
        Walk(document);
        foreach (Span unfinished in open)
        {
            complex(unfinished, false);
        }

        bool Walk(MarkupNode parent)
        {
            Nesting.Check();
            bool any = false;
            for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind != MarkupNodeKind.Element)
                {
                    continue;
                }

                bool word = Ns.Classify(c.NamespaceUriBytes) == NsKind.Wml;
                string name = c.LocalNameString;
                if (word && name == "fldChar")
                {
                    string? type = RedactionSupport.Attr(c, "fldCharType");
                    if (type == "begin")
                    {
                        open.Add(new Span());
                    }

                    foreach (Span s in open.Where(static s => !s.InResult))
                    {
                        s.Machinery.Add(c);
                    }

                    if (open.Count > 0)
                    {
                        Span top = open[^1];
                        if (type == "separate")
                        {
                            top.InResult = true;
                        }
                        else if (type == "end")
                        {
                            if (top.InResult)
                            {
                                top.Machinery.Add(c);
                            }

                            complex(top, false);
                            open.RemoveAt(open.Count - 1);
                        }
                    }

                    continue;
                }

                bool instruction = word && name is "instrText" or "delInstrText";
                if (instruction && open.Count > 0)
                {
                }

                bool content = instruction || (word && name is "t" or "delText" or "tab" or "br" or "cr" or "sym" or "noBreakHyphen" or "softHyphen" or "drawing" or "pict" or "object");
                if (content)
                {
                    // What sits before the separator belongs to the instruction of every field still reading one.
                    foreach (Span s in open.Where(static s => !s.InResult))
                    {
                        s.Machinery.Add(c);
                    }
                }

                bool holds = changed is not null && changed.Contains(c);
                if (holds && !instruction)
                {
                    foreach (Span s in open.Where(static s => s.InResult))
                    {
                        s.Changed = true;
                    }
                }

                holds |= Walk(c);
                if (word && name == "fldSimple")
                {
                    simple(c, holds);
                }

                any |= holds;
            }

            return any;
        }
    }
}
