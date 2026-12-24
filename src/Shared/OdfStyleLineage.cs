using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Odf;

// What an OpenDocument import asks of a style's parent chain, remembered per style. A file may chain all its styles one to the next, so
// walking the whole chain for every property of every use costs the square of the number of styles; here each style is visited once per
// question. One instance serves one conversion, which only reads the document: nothing is shared or has to be forgotten after an edit.
internal sealed class OdfStyleLineage(OdfStyleSet set)
{
    private enum Ask
    {
        PropertyAttribute,
        ElementAttribute,
        MasterPage,
        PropertyGroup,
        PropertyChild,
        ChildOfAnyNamespace,
    }

    private readonly record struct Question(Ask Ask, string Group, string Namespace, string Name);

    // The nearest style of a chain that answers a question, or none; Looped says that the chain never reaches its end.
    private readonly record struct Answer(OdfStyle? Style, bool Looped);

    private readonly Dictionary<Question, Dictionary<OdfStyle, Answer>> _answers = [];
    private readonly List<OdfStyle> _path = [];
    private readonly Dictionary<OdfStyle, int> _onPath = [];

    public OdfStyleSet Set => set;

    /// <summary>The value of an attribute of a property group, as <see cref="OdfStyleSet.Resolve"/> finds it.</summary>
    public string? Resolve(OdfStyle style, string group, string ns, string name) =>
        First(style, new(Ask.PropertyAttribute, group, ns, name)) is { } s ? OdfMarkup.Attribute(s.Properties(group), ns, name) : null;

    /// <summary>As <see cref="Resolve"/>, leaving the family's default style out.</summary>
    public string? ResolveWithoutDefault(OdfStyle style, string group, string ns, string name) =>
        Nearest(style, new(Ask.PropertyAttribute, group, ns, name)).Style is { } s ? OdfMarkup.Attribute(s.Properties(group), ns, name) : null;

    /// <summary>The value of an attribute of the style element itself.</summary>
    public string? ElementAttribute(OdfStyle style, string ns, string name) =>
        First(style, new(Ask.ElementAttribute, string.Empty, ns, name)) is { } s ? OdfMarkup.Attribute(s.Element, ns, name) : null;

    /// <summary>The nearest master page name that is not empty.</summary>
    public string? MasterPage(OdfStyle style) => First(style, new(Ask.MasterPage, string.Empty, string.Empty, string.Empty))?.MasterPageName;

    /// <summary>The nearest property group of a name, or a null node.</summary>
    public MarkupNode PropertyGroup(OdfStyle style, string group) =>
        First(style, new(Ask.PropertyGroup, group, string.Empty, string.Empty)) is { } s ? s.Properties(group) : default;

    /// <summary>The nearest child element of a property group, or a null node.</summary>
    public MarkupNode PropertyChild(OdfStyle style, string group, string ns, string name) =>
        First(style, new(Ask.PropertyChild, group, ns, name)) is { } s ? OdfMarkup.Child(s.Properties(group), ns, name) : default;

    /// <summary>The nearest child of a style element with a local name, in any namespace, or a null node.</summary>
    public MarkupNode Child(OdfStyle style, string localName) =>
        First(style, new(Ask.ChildOfAnyNamespace, string.Empty, string.Empty, localName)) is { } s ? ChildNamed(s, localName) : default;

    // What a style takes from itself and, while it is automatic, from its ancestors: add puts one style's own properties over what its
    // parent has (seed for the style at the top). The first common style ends the chain; the default style takes no part.
    public T Inherit<T>(OdfStyle style, Dictionary<OdfStyle, T> known, T seed, Func<OdfStyle, T, T> add)
    {
        _path.Clear();
        _onPath.Clear();
        T value = seed;
        int loop = -1;
        OdfStyle? current = style;
        while (current is not null && !current.IsDefault)
        {
            if (known.TryGetValue(current, out T? found))
            {
                value = found;
                break;
            }

            if (_onPath.TryGetValue(current, out loop))
            {
                break;
            }

            loop = -1;
            _onPath.Add(current, _path.Count);
            _path.Add(current);
            current = current.IsAutomatic ? Parent(current) : null;
        }

        int end = _path.Count;
        if (loop >= 0)
        {
            // Automatic styles in a ring: each takes from all of them, itself first. Going round twice gives every member its value.
            int length = end - loop;
            for (int i = 2 * length - 1; i >= 0; i--)
            {
                value = add(_path[loop + i % length], value);
                if (i < length)
                {
                    known[_path[loop + i]] = value;
                }
            }

            end = loop;
        }

        for (int i = end - 1; i >= 0; i--)
        {
            value = add(_path[i], value);
            known[_path[i]] = value;
        }

        if (loop >= 0)
        {
            ReportLoop(style);
        }

        return value;
    }

    // The order of OdfStyleSet.Chain: the style, its parents, then the default style unless the parents go round in a ring.
    private OdfStyle? First(OdfStyle style, Question question)
    {
        if (style.IsDefault && Answers(style, question))
        {
            return style;
        }

        Answer answer = Nearest(style, question);
        if (answer.Style is not null || answer.Looped)
        {
            return answer.Style;
        }

        return set.GetDefault(style.Family) is { } def && Answers(def, question) ? def : null;
    }

    private Answer Nearest(OdfStyle style, Question question)
    {
        if (!_answers.TryGetValue(question, out Dictionary<OdfStyle, Answer>? known))
        {
            _answers.Add(question, known = []);
        }

        if (known.TryGetValue(style, out Answer answer))
        {
            return answer;
        }

        _path.Clear();
        _onPath.Clear();
        bool ring = false;
        OdfStyle? current = style;
        while (current is not null)
        {
            if (known.TryGetValue(current, out answer))
            {
                break;
            }

            if (!_onPath.TryAdd(current, 0))
            {
                ring = true;
                answer = new(null, true);
                break;
            }

            _path.Add(current);
            if (!current.IsDefault && Answers(current, question))
            {
                answer = new(current, false);
                break;
            }

            current = Parent(current);
        }

        foreach (OdfStyle s in _path)
        {
            known[s] = answer;
        }

        if (ring)
        {
            ReportLoop(style);
        }

        return answer;
    }

    private OdfStyle? Parent(OdfStyle style) => style.ParentName is { } name ? set.Find(style.Family, name) : null;

    // Reading the whole chain is what reports odf.style-cycle; the set reports it once.
    private void ReportLoop(OdfStyle style)
    {
        if (!_loopReported)
        {
            _loopReported = true;
            foreach (OdfStyle _ in set.Chain(style))
            {
            }
        }
    }

    private bool _loopReported;

    private static bool Answers(OdfStyle style, Question question) => question.Ask switch
    {
        Ask.PropertyAttribute => OdfMarkup.Attribute(style.Properties(question.Group), question.Namespace, question.Name) is not null,
        Ask.ElementAttribute => OdfMarkup.Attribute(style.Element, question.Namespace, question.Name) is not null,
        Ask.MasterPage => style.MasterPageName is { Length: > 0 },
        Ask.PropertyGroup => !style.Properties(question.Group).IsNull,
        Ask.PropertyChild => !OdfMarkup.Child(style.Properties(question.Group), question.Namespace, question.Name).IsNull,
        _ => !ChildNamed(style, question.Name).IsNull,
    };

    private static MarkupNode ChildNamed(OdfStyle style, string localName)
    {
        foreach (MarkupNode c in style.Element.ChildElements)
        {
            if (c.LocalNameString == localName)
            {
                return c;
            }
        }

        return default;
    }
}
