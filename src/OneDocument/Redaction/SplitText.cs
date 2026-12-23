using System.Security;
using System.Text;
using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Redaction;

// XML 1.0 §2.4 to §2.7: comments, processing instructions and CDATA sections cut one piece of character data into several nodes that an
// application reads as one. Where the joined text holds a match, it is written back as one text node, which the later passes redact.
internal static class SplitText
{
    public static bool Join(MarkupNode parent, Func<MarkupNode, string, bool> holdsMatch)
    {
        Nesting.Check();
        var run = new List<MarkupNode>();
        var text = new StringBuilder();
        bool elements = false;
        for (MarkupNode c = parent.FirstChild; !c.IsNull && !elements; c = c.NextSibling)
        {
            elements = c.Kind == MarkupNodeKind.Element;
        }

        bool changed = false;
        int pieces = 0;
        bool cdata = false;
        for (MarkupNode c = parent.FirstChild; ;)
        {
            MarkupNode next = c.IsNull ? default : c.NextSibling;
            if (!c.IsNull && c.Kind != MarkupNodeKind.Element)
            {
                run.Add(c);
                if (c.Kind == MarkupNodeKind.Text)
                {
                    text.Append(c.InnerText);
                    pieces++;
                }
                else if (c.Kind == MarkupNodeKind.CData)
                {
                    text.Append(Encoding.UTF8.GetString(c.RawContent));
                    pieces++;
                    cdata = true;
                }

                c = next;
                continue;
            }

            // A lone CDATA section between elements joins too: replacing it in place would drop its siblings.
            if ((pieces > 1 || (cdata && elements)) && holdsMatch(parent, text.ToString()))
            {
                string joined = text.ToString();
                if (elements)
                {
                    run[0].InsertXmlBefore(Encoding.UTF8.GetBytes(SecurityElement.Escape(joined).Replace("\r", "&#13;", StringComparison.Ordinal)));
                    foreach (MarkupNode node in run)
                    {
                        node.Remove();
                    }
                }
                else
                {
                    parent.SetText(joined);
                }

                changed = true;
            }

            if (c.IsNull)
            {
                return changed;
            }

            changed |= Join(c, holdsMatch);
            run.Clear();
            text.Clear();
            pieces = 0;
            cdata = false;
            c = next;
        }
    }
}
