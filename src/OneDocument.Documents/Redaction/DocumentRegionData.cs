using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// Content controls of removed paragraphs, the data they are bound to, and fields that repeat a removed heading.
internal static partial class DocumentRegions
{
    private readonly record struct Binding(string Store, string XPath, string Prefixes);

    // Removes what the controls around and inside the removed paragraphs say about them, and returns what they were bound to.
    private static List<Binding> ContentControls(OpcPackage package, string main, MarkupNode body, HashSet<MarkupNode> selected, RedactionReport report, OfficeLimits limits)
    {
        var bindings = new List<Binding>();
        var placeholders = new HashSet<string>(StringComparer.Ordinal);
        var cleared = new HashSet<MarkupNode>();
        List<MarkupNode> controls = RedactionSupport.Descendants(body).Where(static e => RedactionSupport.Is(e, NsKind.Wml, "sdt")).ToList();
        foreach (MarkupNode sdt in controls)
        {
            bool inside = HasAncestor(sdt, selected);
            List<MarkupNode> own = RedactionSupport.Descendants(sdt).Where(IsParagraph).ToList();
            if (!inside && !own.Exists(selected.Contains))
            {
                continue;
            }

            bool whole = inside || own.TrueForAll(selected.Contains);
            foreach (MarkupNode properties in RedactionSupport.ChildrenNamed(sdt, "sdtPr").ToList())
            {
                foreach (MarkupNode binding in RedactionSupport.ChildrenNamed(properties, "dataBinding").ToList())
                {
                    // A repeating section is bound to the list of its items; each removed item names its own values.
                    if (!RedactionSupport.ChildrenNamed(properties, "repeatingSection").Any())
                    {
                        bindings.Add(new Binding(RedactionSupport.Attr(binding, "storeItemID") ?? string.Empty, RedactionSupport.Attr(binding, "xpath") ?? string.Empty, RedactionSupport.Attr(binding, "prefixMappings") ?? string.Empty));
                    }

                    binding.Remove();
                }

                if (!whole)
                {
                    continue;
                }

                cleared.Add(sdt);
                foreach (MarkupNode e in properties.ChildElements.ToList())
                {
                    switch (e.LocalNameString)
                    {
                        case "placeholder":
                            foreach (MarkupNode docPart in RedactionSupport.ChildrenNamed(e, "docPart"))
                            {
                                if (RedactionSupport.Attr(docPart, "val") is { } name && !name.StartsWith("DefaultPlaceholder", StringComparison.Ordinal))
                                {
                                    placeholders.Add(name);
                                }
                            }

                            e.Remove();
                            break;
                        case "alias" or "tag" or "showingPlcHdr":
                            e.Remove();
                            break;
                        case "dropDownList" or "comboBox":
                            foreach (MarkupNode item in e.ChildElements.ToList())
                            {
                                item.Remove();
                            }

                            RemoveByLocalName(e, "lastValue");
                            break;
                        case "date":
                            RemoveByLocalName(e, "fullDate");
                            break;
                        case "repeatingSection":
                            foreach (MarkupNode title in RedactionSupport.ChildrenNamed(e, "sectionTitle").ToList())
                            {
                                title.Remove();
                            }

                            break;
                    }
                }

                report.Add("region-content-control", main, 1);
            }
        }

        // Another control bound to the same value shows it too.
        if (bindings.Count > 0)
        {
            foreach (MarkupNode sdt in controls.Where(s => !cleared.Contains(s)))
            {
                if (!RedactionSupport.ChildrenNamed(sdt, "sdtPr").SelectMany(static p => RedactionSupport.ChildrenNamed(p, "dataBinding").ToList())
                    .Any(b => bindings.Exists(x => x.Store == RedactionSupport.Attr(b, "storeItemID") && x.XPath == RedactionSupport.Attr(b, "xpath"))))
                {
                    continue;
                }

                foreach (MarkupNode t in RedactionSupport.Descendants(sdt).Where(static e => e.LocalNameString == "t").ToList())
                {
                    t.SetText(string.Empty);
                }

                report.Add("region-content-control", main, 1);
            }
        }

        // ECMA-376 Part 1: a control's own placeholder text is kept in the glossary.
        if (placeholders.Count > 0)
        {
            Placeholders(package, main, placeholders, report, limits);
        }

        return bindings;
    }

    private static void RemoveByLocalName(MarkupNode e, string local)
    {
        foreach (MarkupAttributeRef a in e.Attributes)
        {
            if (!a.IsNamespaceDeclaration && a.LocalName.SequenceEqual(Encoding.UTF8.GetBytes(local)))
            {
                e.RemoveAttribute(Encoding.UTF8.GetString(a.RawName));
                return;
            }
        }
    }

    private static void Placeholders(OpcPackage package, string main, HashSet<string> names, RedactionReport report, OfficeLimits limits)
    {
        foreach (string part in RedactionSupport.RelatedParts(package, main, "/glossaryDocument").ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                report.Unchecked("redaction.region-failed", part, "The placeholder text of a removed content control could not be read.");
                continue;
            }

            int n = 0;
            foreach (MarkupNode docPart in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "docPart" && RedactionSupport.ChildrenNamed(e, "docPartPr").Any()).ToList())
            {
                if (!RedactionSupport.ChildrenNamed(docPart, "docPartPr").SelectMany(static p => RedactionSupport.ChildrenNamed(p, "name").ToList())
                    .Any(e => RedactionSupport.Attr(e, "val") is { } v && names.Contains(v)))
                {
                    continue;
                }

                foreach (MarkupNode t in RedactionSupport.Descendants(docPart).Where(static e => e.LocalNameString == "t").ToList())
                {
                    t.SetText(string.Empty);
                    n++;
                }
            }

            RedactionSupport.Save(package, part, doc);
            report.Add("region-content-control", part, n);
        }
    }

    // ECMA-376 Part 1: a bound control takes its text from an XML part, and Word writes it back from there. The bound node is emptied.
    private static void BoundData(OpcPackage package, string main, List<Binding> bindings, RedactionReport report, OfficeLimits limits)
    {
        if (bindings.Count == 0)
        {
            return;
        }

        var stores = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (string owner in package.Parts.Select(static p => p.Name).ToList())
        {
            foreach (string props in RedactionSupport.RelatedParts(package, owner, "/customXmlProps").ToList())
            {
                if (RedactionSupport.Load(package, props, limits) is { Root.IsNull: false } doc && RedactionSupport.Attr(doc.Root, "itemID") is { } id)
                {
                    stores[id] = owner;
                }
            }
        }

        // The built-in stores: core and extended document properties ([MS-OI29500]).
        foreach (string name in package.Parts.Select(static p => p.Name))
        {
            if (name.EndsWith("/docProps/core.xml", StringComparison.OrdinalIgnoreCase))
            {
                stores.TryAdd("{6C3C8BC8-F283-45AE-878A-BAB7291924A1}", name);
            }
            else if (name.EndsWith("/docProps/app.xml", StringComparison.OrdinalIgnoreCase))
            {
                stores.TryAdd("{6668398D-A668-4E3E-A5EB-62B293D839F1}", name);
            }
        }

        // Every node is found before any is emptied: one binding can name a node inside another's.
        var docs = new Dictionary<string, MarkupDocument>(StringComparer.Ordinal);
        var nodes = new List<(MarkupNode Node, string? Attribute)>();
        foreach (Binding binding in bindings.Distinct())
        {
            MarkupDocument? doc = null;
            if (stores.TryGetValue(binding.Store, out string? part) && !docs.TryGetValue(part, out doc) && RedactionSupport.Load(package, part, limits) is { Root.IsNull: false } loaded)
            {
                docs[part] = doc = loaded;
            }

            if (doc is null || !Find(doc, binding, out MarkupNode node, out string? attribute))
            {
                report.Unchecked("redaction.unchecked", part ?? main, "A removed content control was bound to data that cannot be followed, so Word may bring the value back.");
            }
            else if (!node.IsNull)
            {
                nodes.Add((node, attribute));
            }
        }

        foreach ((MarkupNode node, string? attribute) in nodes)
        {
            if (attribute is not null)
            {
                node.SetAttribute(attribute, string.Empty);
            }
            else
            {
                foreach (MarkupNode leaf in RedactionSupport.Descendants(node).Prepend(node).Where(static e => !e.ChildElements.Any()).ToList())
                {
                    leaf.SetText(string.Empty);
                }
            }
        }

        foreach ((string part, MarkupDocument doc) in docs)
        {
            if (doc.IsModified)
            {
                RedactionSupport.Save(package, part, doc);
                report.Add("region-bound-data", part, 1);
            }
        }
    }

    // The XPath that Word writes in a binding: child steps with a prefix and a position, and at the end perhaps an attribute.
    // False when the path is of another form; a path that leads nowhere gives no node, and then there is nothing Word could bring back.
    private static bool Find(MarkupDocument doc, Binding binding, out MarkupNode node, out string? attributeName)
    {
        node = default;
        attributeName = null;
        var prefixes = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (string mapping in binding.Prefixes.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            int eq = mapping.IndexOf('=', StringComparison.Ordinal);
            if (eq > 6 && mapping.StartsWith("xmlns:", StringComparison.Ordinal))
            {
                prefixes[mapping[6..eq]] = mapping[(eq + 1)..].Trim('\'', '"');
            }
        }

        string[] steps = binding.XPath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        if (steps.Length == 0 || binding.XPath.Contains("//", StringComparison.Ordinal))
        {
            return false;
        }

        MarkupNode current = default;
        for (int i = 0; i < steps.Length; i++)
        {
            string step = steps[i];
            bool attribute = step.StartsWith('@');
            int position = 1;
            int bracket = step.IndexOf('[', StringComparison.Ordinal);
            if (bracket >= 0)
            {
                if (!step.EndsWith(']') || !int.TryParse(step.AsSpan(bracket + 1, step.Length - bracket - 2), NumberStyles.None, CultureInfo.InvariantCulture, out position))
                {
                    return false;
                }

                step = step[..bracket];
            }

            step = step.TrimStart('@');
            int colon = step.IndexOf(':', StringComparison.Ordinal);
            string local = step[(colon + 1)..];
            string? ns = colon < 0 ? null : prefixes.GetValueOrDefault(step[..colon]);
            if (attribute)
            {
                if (i != steps.Length - 1 || current.IsNull)
                {
                    return false;
                }

                foreach (MarkupAttributeRef a in current.Attributes)
                {
                    if (!a.IsNamespaceDeclaration && a.LocalName.SequenceEqual(Encoding.UTF8.GetBytes(local)))
                    {
                        node = current;
                        attributeName = Encoding.UTF8.GetString(a.RawName);
                    }
                }

                return true;
            }

            bool Matches(MarkupNode e) => e.LocalNameString == local && (ns is null || Encoding.UTF8.GetString(e.NamespaceUriBytes) == ns);
            current = i == 0
                ? (position == 1 && Matches(doc.Root) ? doc.Root : default)
                : current.ChildElements.Where(Matches).Skip(position - 1).FirstOrDefault();
            if (current.IsNull)
            {
                return true;
            }
        }

        node = current;
        return true;
    }

    // A STYLEREF field in a header or footer repeats a heading of the body; its stored result goes with the heading.
    private static void StyleReferences(OpcPackage package, string main, List<string> removedText, RedactionReport report, OfficeLimits limits)
    {
        bool Repeats(IEnumerable<MarkupNode> texts)
        {
            string shown = string.Concat(texts.Where(static e => e.LocalNameString == "t").Select(static e => e.InnerText)).Trim();
            return shown.Length > 0 && removedText.Exists(r => r.Contains(shown, StringComparison.Ordinal));
        }

        static bool IsStyleRef(string code) => code.TrimStart().StartsWith("STYLEREF", StringComparison.OrdinalIgnoreCase);

        foreach (string part in RedactionSupport.RelatedParts(package, main, "/header").Concat(RedactionSupport.RelatedParts(package, main, "/footer")).ToList())
        {
            if (RedactionSupport.Load(package, part, limits) is not { Root.IsNull: false } doc)
            {
                continue;
            }

            var results = new List<IEnumerable<MarkupNode>>(Fields(doc.Root).Where(f => IsStyleRef(f.Code.ToString())).Select(static f => f.Result));
            results.AddRange(RedactionSupport.Descendants(doc.Root).Where(e => e.LocalNameString == "fldSimple" && IsStyleRef(RedactionSupport.Attr(e, "instr") ?? string.Empty))
                .Select(static e => RedactionSupport.Descendants(e)));
            int n = 0;
            foreach (IEnumerable<MarkupNode> result in results)
            {
                List<MarkupNode> nodes = result.ToList();
                if (!Repeats(nodes))
                {
                    continue;
                }

                foreach (MarkupNode t in nodes.Where(static e => e.LocalNameString == "t"))
                {
                    t.SetText(string.Empty);
                }

                n++;
            }

            RedactionSupport.Save(package, part, doc);
            report.Add("region-field", part, n);
        }
    }
}
