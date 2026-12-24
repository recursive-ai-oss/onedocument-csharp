using System.Linq;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Documents.Styles;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Schema;
using RecursiveAI.OneDocument.Operations;

namespace RecursiveAI.OneDocument.Documents;

internal sealed partial class DocumentMerger
{
    private readonly Dictionary<string, string> _styleMap = new(StringComparer.Ordinal);
    private readonly HashSet<string> _mappedStyleIds = new(StringComparer.Ordinal);
    private TargetStyles? _targetStyles;

    // The destination's styles by id, name, and type and name. They are read once and then kept up as styles are added and replaced:
    // looking through all of them for each source style takes the square of their number.
    private sealed class TargetStyles
    {
        public readonly HashSet<string> Ids = new(StringComparer.Ordinal);
        public readonly HashSet<string> Names = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, StyleDefinition>[] _byTypeAndName =
        [
            new(StringComparer.OrdinalIgnoreCase), new(StringComparer.OrdinalIgnoreCase),
            new(StringComparer.OrdinalIgnoreCase), new(StringComparer.OrdinalIgnoreCase),
        ];

        public static string Key(StyleDefinition s) => s.Name ?? s.Id;

        public StyleDefinition? Find(StyleType type, string name) => _byTypeAndName[(int)type].GetValueOrDefault(name);

        // The first style of a type and name in file order is the one that is matched.
        public void Add(StyleDefinition s)
        {
            Ids.Add(s.Id);
            if (s.Name is { } name)
            {
                Names.Add(name);
            }

            _byTypeAndName[(int)s.Type].TryAdd(Key(s), s);
        }

        public void Replace(string key, StyleDefinition with) => _byTypeAndName[(int)with.Type][key] = with;
    }

    private TargetStyles Target
    {
        get
        {
            if (_targetStyles is null)
            {
                _targetStyles = new TargetStyles();
                foreach (StyleDefinition s in _dst.Styles.Styles)
                {
                    _targetStyles.Add(s);
                }
            }

            return _targetStyles;
        }
    }

    private void SetStyleMap(string srcId, string id)
    {
        _styleMap[srcId] = id;
        _mappedStyleIds.Add(id);
    }

    internal static string PartOf(Document d, MarkupNode node) =>
        node.Document is { } doc ? d.Parts.NameOf(doc) ?? d.MainPartName : d.MainPartName;

    // ECMA-376 Part 1 §17.7.4.17 (style): styles are matched by name and type, as Word matches them when it pastes between documents.
    // Content refers to a style by id, so every reference in the copied content is rewritten through this map.
    private int _referenceDepth;

    private string MapStyle(string srcId)
    {
        if (_styleMap.TryGetValue(srcId, out string? mapped))
        {
            return mapped;
        }

        // Copying a style copies the styles it names, one level for each.
        Nesting.Check(++_referenceDepth, _src.Context.Limits);
        string result = MapNewStyle(srcId);
        _referenceDepth--;
        return result;
    }

    private string MapNewStyle(string srcId)
    {
        StyleDefinition? s = _same ? null : _src.Styles.Find(srcId);
        if (s is null)
        {
            SetStyleMap(srcId, srcId);
            return srcId;
        }

        string name = s.Name ?? srcId;
        StyleDefinition? d = Target.Find(s.Type, name);
        if (d is null)
        {
            string id = Target.Ids.Contains(srcId) ? UniqueStyleId(srcId) : srcId;
            CopyStyle(s, id, newName: null, keepDefault: false);
            _r.Count("styles");
            return id;
        }

        if (MergeText.Canonical(s.Markup.Node.OuterXml, ignoreStyleId: true) == MergeText.Canonical(d.Markup.Node.OuterXml, ignoreStyleId: true))
        {
            SetStyleMap(srcId, d.Id);
            return d.Id;
        }

        switch (_o.Styles)
        {
            case StyleConflict.UseSource:
                SetStyleMap(srcId, d.Id);
                string kept = d.Id; // the element d stands on is gone once it is replaced
                ReplaceStyle(s, d);
                _r.Resolve(new MergeResolution("merge.style-conflict", name, "used source",
                    "The style '" + name + "' is defined differently in the source; the destination's definition was replaced, so text already in the destination that uses it changes."));
                return kept;
            case StyleConflict.KeepBoth:
                string newName = UniqueStyleName(name);
                string newId = UniqueStyleId(srcId);
                CopyStyle(s, newId, newName, keepDefault: false);
                _r.Count("styles");
                _r.Resolve(new MergeResolution("merge.style-conflict", name, "kept both",
                    "The style '" + name + "' is defined differently in the source; it was added as '" + newName + "' and the copied content uses that."));
                return newId;
            default:
                SetStyleMap(srcId, d.Id);
                _r.Resolve(new MergeResolution("merge.style-conflict", name, "kept destination",
                    "The style '" + name + "' is defined differently in the source; the copied content takes the destination's definition."));
                return d.Id;
        }
    }

    private string UniqueStyleId(string id)
    {
        for (int i = 2; ; i++)
        {
            string candidate = id + Num(i);
            if (!Target.Ids.Contains(candidate) && !_mappedStyleIds.Contains(candidate))
            {
                return candidate;
            }
        }
    }

    private string UniqueStyleName(string name)
    {
        for (int i = 2; ; i++)
        {
            string candidate = name + " (" + Num(i) + ")";
            if (!Target.Names.Contains(candidate))
            {
                return candidate;
            }
        }
    }

    private void CopyStyle(StyleDefinition s, string newId, string? newName, bool keepDefault)
    {
        SetStyleMap(s.Id, newId);
        MarkupNode root = _dst.Styles.EnsureRootForMerge().Node;
        byte[] xml = MarkupFragment.Serialize(
            s.Markup.Node,
            root,
            MakeOptions(PartOf(_src, s.Markup.Node), PartOf(_dst, root), StyleHook(newId, newName, keepDefault)));
        TargetStyles target = Target;
        root.AppendXml(xml);
        _dst.Styles.Invalidate();
        target.Add(new StyleDefinition(_dst.Styles, new MarkupRef(root.LastChild)));
    }

    private void ReplaceStyle(StyleDefinition s, StyleDefinition d)
    {
        MarkupNode root = d.Markup.Node.Parent;
        byte[] xml = MarkupFragment.Serialize(
            s.Markup.Node,
            root,
            MakeOptions(PartOf(_src, s.Markup.Node), PartOf(_dst, root), StyleHook(d.Id, null, d.IsDefault)));
        TargetStyles target = Target;
        MarkupNode before = d.Markup.Node.PreviousSibling;
        string oldName = TargetStyles.Key(d);
        d.Markup.Node.ReplaceWithXml(xml);
        _dst.Styles.Invalidate();
        var replaced = new StyleDefinition(_dst.Styles, new MarkupRef(before.IsNull ? root.FirstChild : before.NextSibling));
        if (string.Equals(oldName, TargetStyles.Key(replaced), StringComparison.OrdinalIgnoreCase))
        {
            target.Replace(oldName, replaced);
        }
        else
        {
            _targetStyles = null; // the old name no longer finds it: read the styles again
        }
    }

    private static ExtraRewrite StyleHook(string id, string? name, bool keepDefault) => (e, eLocal, aLocal, value) =>
    {
        if (eLocal == "style" && aLocal == "styleId")
        {
            return AttributeEdit.Set(id);
        }

        if (eLocal == "style" && aLocal == "default")
        {
            return keepDefault ? AttributeEdit.Set("1") : AttributeEdit.Remove;
        }

        if (name is not null && eLocal == "name" && aLocal == "val" && e.Parent is { IsNull: false } p && p.LocalNameString == "style")
        {
            return AttributeEdit.Set(name);
        }

        return null;
    };
}
