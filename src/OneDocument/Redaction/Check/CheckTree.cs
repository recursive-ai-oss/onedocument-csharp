using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup.Xml;

namespace RecursiveAI.OneDocument.Redaction.Check;

// A small read-only tree of one XML part with every name resolved and every value decoded. The check builds its own so that nothing it
// looks at has been interpreted by anything else.
internal sealed class CheckNode
{
    public string Ns = string.Empty;

    /// <summary>What CheckVocabulary.Family says of the namespace, looked up once.</summary>
    public string? Family;
    public string Name = string.Empty;
    public List<(string Ns, string Name, string Value)>? Attributes;
    public List<CheckNode>? Children;

    /// <summary>The character data of a text node; null for an element.</summary>
    public string? Text;

    public bool IsElement => Text is null;

    public IEnumerable<CheckNode> Elements => Children?.Where(static c => c.IsElement) ?? [];

    public CheckNode? Child(string name) => Elements.FirstOrDefault(c => c.Name == name);

    public string? Attribute(string name)
    {
        if (Attributes is not null)
        {
            foreach ((string _, string n, string v) in Attributes)
            {
                if (n == name)
                {
                    return v;
                }
            }
        }

        return null;
    }

    public IEnumerable<CheckNode> Descendants()
    {
        var stack = new Stack<CheckNode>();
        stack.Push(this);
        while (stack.TryPop(out CheckNode? n))
        {
            yield return n;
            if (n.Children is { } children)
            {
                for (int i = children.Count - 1; i >= 0; i--)
                {
                    if (children[i].IsElement)
                    {
                        stack.Push(children[i]);
                    }
                }
            }
        }
    }

    // The element's own character data; comments and references inside it do not split it.
    public string OwnText()
    {
        if (Children is null)
        {
            return string.Empty;
        }

        if (Children.Count == 1)
        {
            return Children[0].Text ?? string.Empty;
        }

        var sb = new StringBuilder();
        foreach (CheckNode c in Children)
        {
            sb.Append(c.Text);
        }

        return sb.ToString();
    }

    // XML 1.0 4.3.3: the declaration names the encoding. The bytes are read here as UTF-8 (or as the UTF-16 their first bytes show),
    // so another name, under which an application would read them differently, is not read at all.
    private static bool DeclaresAnotherEncoding(ReadOnlySpan<byte> data)
    {
        if (!data.StartsWith("<?xml"u8) || data.IndexOf("?>"u8) is not (> 0 and int end))
        {
            return false;
        }

        string declaration = Encoding.UTF8.GetString(data[..end]);
        int at = declaration.IndexOf("encoding", StringComparison.Ordinal);
        if (at < 0)
        {
            return false;
        }

        ReadOnlySpan<char> rest = declaration.AsSpan(at + 8).TrimStart().TrimStart('=').TrimStart();
        int close = rest.Length > 1 && rest[0] is '"' or '\'' ? rest[1..].IndexOf(rest[0]) : -1;
        return close < 0 || rest.Slice(1, close).ToString().ToUpperInvariant() is not ("UTF-8" or "UTF8" or "US-ASCII" or "ASCII" or "UTF-16" or "UTF-16LE" or "UTF-16BE");
    }

    // Returns the document element; comments and processing instructions go to asides.
    public static CheckNode Parse(ReadOnlySpan<byte> data, OfficeLimits limits, List<string> asides)
    {
        if (XmlEncoding.TryDetect(data, out XmlEncodingKind kind, out int bom))
        {
            if (kind is XmlEncodingKind.Utf16LittleEndian or XmlEncodingKind.Utf16BigEndian)
            {
                data = XmlEncoding.Utf16ToUtf8(data[bom..], kind == XmlEncodingKind.Utf16BigEndian);
            }
            else if (kind != XmlEncodingKind.Utf8)
            {
                throw new FormatException("Unsupported XML encoding.");
            }
            else
            {
                data = data[bom..];
            }
        }
        else
        {
            throw new FormatException("Unsupported XML encoding.");
        }

        if (DeclaresAnotherEncoding(data))
        {
            throw new FormatException("Unsupported XML encoding.");
        }

        var tokenizer = new XmlTokenizer(data, new XmlLimits
        {
            MaxDepth = limits.MaxXmlDepth,
            MaxAttributeCount = limits.MaxXmlAttributeCount,
            MaxNameLength = limits.MaxXmlNameLength,
        });
        var names = new Dictionary<string, string>(StringComparer.Ordinal);
        string Intern(ReadOnlySpan<byte> bytes)
        {
            string s = Encoding.UTF8.GetString(bytes);
            if (names.TryGetValue(s, out string? known))
            {
                return known;
            }

            names[s] = s;
            return s;
        }

        var families = new Dictionary<string, string?>(ReferenceEqualityComparer.Instance);
        var document = new CheckNode { Children = [] };
        var open = new Stack<CheckNode>();
        open.Push(document);
        while (tokenizer.Read())
        {
            switch (tokenizer.Kind)
            {
                case XmlTokenKind.StartElement:
                case XmlTokenKind.EmptyElement:
                    var node = new CheckNode { Ns = Intern(tokenizer.NamespaceUri), Name = Intern(tokenizer.LocalName) };
                    if (!families.TryGetValue(node.Ns, out string? family))
                    {
                        families[node.Ns] = family = CheckVocabulary.Family(node.Ns);
                    }

                    node.Family = family;
                    foreach (XmlAttributeToken a in tokenizer.Attributes)
                    {
                        if (!a.IsNamespaceDeclaration)
                        {
                            (node.Attributes ??= []).Add((Intern(a.NamespaceUri), Intern(a.LocalName), XmlText.GetString(a.RawValue, isAttributeValue: true)));
                        }
                        else if (a.RawValue.Length > 0 && CheckVocabulary.Family(XmlText.GetString(a.RawValue, isAttributeValue: true)) is null)
                        {
                            // A namespace name is an attribute value too.
                            asides.Add(XmlText.GetString(a.RawValue, isAttributeValue: true));
                        }
                    }

                    CheckNode parent = open.Peek();
                    (parent.Children ??= []).Add(node);
                    if (tokenizer.Kind == XmlTokenKind.StartElement)
                    {
                        open.Push(node);
                    }

                    break;
                case XmlTokenKind.EndElement:
                    open.Pop();
                    break;
                case XmlTokenKind.Text:
                case XmlTokenKind.Whitespace:
                    Text(open.Peek(), XmlText.GetString(tokenizer.Raw));
                    break;
                case XmlTokenKind.CData:
                    Text(open.Peek(), Encoding.UTF8.GetString(tokenizer.Content));
                    break;
                case XmlTokenKind.Comment:
                case XmlTokenKind.ProcessingInstruction:
                    asides.Add(Encoding.UTF8.GetString(tokenizer.Raw));
                    break;
            }
        }

        return document.Elements.FirstOrDefault() ?? throw new FormatException("No document element.");

        static void Text(CheckNode parent, string value) => (parent.Children ??= []).Add(new CheckNode { Text = value });
    }
}
