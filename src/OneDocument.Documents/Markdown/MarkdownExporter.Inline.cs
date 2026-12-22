using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Equations;
using RecursiveAI.OneDocument.TextExtraction;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Documents.Notes;
using RecursiveAI.OneDocument.Documents.Styles;

namespace RecursiveAI.OneDocument.Documents.Markdown;

internal sealed partial class MarkdownExporter
{
    private abstract class It;

    private sealed class TextIt(string text, bool bold, bool italic, bool strike, bool code) : It
    {
        public string Text { get; } = text;

        public bool Bold { get; } = bold;

        public bool Italic { get; } = italic;

        public bool Strike { get; } = strike;

        public bool Code { get; } = code;

        public bool SameFormat(TextIt o) => Bold == o.Bold && Italic == o.Italic && Strike == o.Strike && Code == o.Code;
    }

    private sealed class BreakIt : It;

    private sealed class RawIt(string markdown) : It
    {
        public string Markdown { get; } = markdown;
    }

    private sealed class LinkIt(string url, List<It> inner) : It
    {
        public string Url { get; } = url;

        public List<It> Inner { get; } = inner;
    }

    private sealed class FieldState(string instruction, List<It> saved)
    {
        public StringBuilder Instruction { get; } = new(instruction);

        public List<It> Saved { get; } = saved;

        public bool InInstruction { get; set; } = true;
    }

    private List<It> _cur = [];
    private readonly Stack<FieldState> _fields = new();

    // ---- gathering the inline content of a paragraph ----------------------------------------------------------------------------

    private List<It> GatherParagraph(Paragraph p)
    {
        _cur = [];
        _fields.Clear();
        Gather(p.Inlines(), 0);
        while (_fields.Count > 0)
        {
            EndField();
        }

        return _cur;
    }

    private string RenderParagraph(Paragraph p, bool inTable, bool heading)
    {
        List<It> items = GatherParagraph(p);
        var sb = new StringBuilder();
        bool lineStart = true;
        EmitItems(items, sb, ref lineStart, inTable, heading);
        string markdown = sb.ToString().Trim(' ');
        // Dollars first: a bare address must see the backslashes that adds. The paragraphs of a table cell are one stretch, guarded by the cell.
        return GuardTableRows(MarkdownWriting.GuardAutolinks(inTable ? markdown : GuardDollars(markdown)));
    }

    private string RawText(Paragraph p)
    {
        var sb = new StringBuilder();
        void Walk(List<It> items)
        {
            foreach (It it in items)
            {
                switch (it)
                {
                    case TextIt t:
                        sb.Append(t.Text);
                        break;
                    case BreakIt:
                        sb.Append('\n');
                        break;
                    case LinkIt l:
                        Walk(l.Inner);
                        break;
                }
            }
        }

        Walk(GatherParagraph(p));
        return sb.ToString();
    }

    private void Gather(IEnumerable<InlineElement> inlines, int depth)
    {
        if (depth > 64)
        {
            return;
        }

        foreach (InlineElement e in inlines)
        {
            switch (e)
            {
                case Run r:
                    GatherRun(r);
                    break;
                case Hyperlink h:
                    GatherHyperlink(h, depth);
                    break;
                case SimpleField f:
                    {
                        string instr = f.Instruction ?? string.Empty;
                        if (TryHyperlinkTarget(instr, out string? target) && target is not null)
                        {
                            List<It> saved = _cur;
                            _cur = [];
                            Gather(f.Inlines(), depth + 1);
                            List<It> inner = _cur;
                            _cur = saved;
                            AddLink(target, inner);
                        }
                        else
                        {
                            Gather(f.Inlines(), depth + 1);
                        }

                        break;
                    }

                case InlineGroup g:
                    if (g.ElementName is "del" or "moveFrom")
                    {
                        break;
                    }

                    Gather(g.Inlines(), depth + 1);
                    break;
                case InlineContentControl c:
                    Gather(c.Inlines(), depth + 1);
                    break;
                case OtherInline o:
                    GatherOther(o);
                    break;
            }
        }
    }

    private void GatherOther(OtherInline o)
    {
        string name = o.Markup.LocalNameText;
        if (name is "oMath" or "oMathPara")
        {
            _loss.Report("loss.markdown-equation", "equations", 1, "Equations were written as their linear text, not as math.");
            string linear = MathLinearizer.Linearize(OmmlReader.Read(o.Markup.Node, out _));
            _cur.Add(new TextIt(linear, false, false, false, false));
        }
        else if (name == "AlternateContent")
        {
            _loss.Report("loss.markdown-drawing", "drawings", 1, "Shapes, text boxes, charts and diagrams have no Markdown form and were left out.");
        }
    }

    private void GatherHyperlink(Hyperlink h, int depth)
    {
        string? url = null;
        string? anchor = h.Anchor;
        if (h.RelationshipId is { } rid)
        {
            foreach (Relationship rel in _doc.Package.GetRelationships(_part))
            {
                if (rel.Id == rid)
                {
                    url = rel.Target;
                    break;
                }
            }
        }

        if (anchor is not null && url is null)
        {
            url = _bookmarkSlugs.TryGetValue(anchor, out string? slug) ? "#" + slug
                : anchor.StartsWith("md_", StringComparison.Ordinal) ? "#" + anchor[3..].Replace('_', '-')
                : null;
            if (url is null)
            {
                _loss.Report("loss.markdown-link-anchor", "links to bookmarks", 1, "A link to a bookmark that is not on a heading was written as its text only.");
            }
        }
        else if (anchor is not null && url is not null)
        {
            url += "#" + anchor;
        }

        if (url is null)
        {
            Gather(h.Inlines(), depth + 1);
            return;
        }

        List<It> saved = _cur;
        _cur = [];
        Gather(h.Inlines(), depth + 1);
        List<It> inner = _cur;
        _cur = saved;
        AddLink(url, inner);
    }

    // Only a known kind of address is written as a link; otherwise the text stays as text.
    private void AddLink(string url, List<It> inner)
    {
        if (SafeUrl.Link(url, file: true) is { } safe)
        {
            _cur.Add(new LinkIt(safe, inner));
            return;
        }

        _cur.AddRange(inner);
        if (url.Trim().Length > 0)
        {
            _loss.Report("loss.markdown-unsafe-link", "unsafe links", 1, "A link that is not http, https, mailto, tel, ftp, file or a relative address was written as its text only.");
        }
    }

    // HYPERLINK "target" [\l "anchor"] (ECMA-376 Part 1 §17.16.5.25).
    private bool TryHyperlinkTarget(string instruction, out string? target)
    {
        target = null;
        string t = instruction.Trim();
        if (!t.StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        string rest = t[9..].Trim();
        string? url = null;
        string? local = null;
        int i = 0;
        while (i < rest.Length)
        {
            while (i < rest.Length && rest[i] == ' ')
            {
                i++;
            }

            if (i >= rest.Length)
            {
                break;
            }

            string token;
            if (rest[i] == '"')
            {
                int close = rest.IndexOf('"', i + 1);
                if (close < 0)
                {
                    close = rest.Length;
                }

                token = rest[(i + 1)..close];
                i = close + 1;
            }
            else
            {
                int end = rest.IndexOf(' ', i);
                if (end < 0)
                {
                    end = rest.Length;
                }

                token = rest[i..end];
                i = end;
            }

            if (token == "\\l")
            {
                while (i < rest.Length && rest[i] == ' ')
                {
                    i++;
                }

                if (i < rest.Length && rest[i] == '"')
                {
                    int close = rest.IndexOf('"', i + 1);
                    close = close < 0 ? rest.Length : close;
                    local = rest[(i + 1)..close];
                    i = close + 1;
                }
            }
            else if (token.StartsWith('\\'))
            {
                continue;
            }
            else
            {
                url ??= token;
            }
        }

        if (local is not null)
        {
            target = _bookmarkSlugs.TryGetValue(local, out string? slug) ? "#" + slug : null;
            return target is not null || url is not null;
        }

        target = url;
        return url is not null;
    }

    private void BeginField() => _fields.Push(new FieldState(string.Empty, _cur));

    private void EndField()
    {
        FieldState f = _fields.Pop();
        List<It> result = _cur;
        _cur = f.Saved;
        if (f.InInstruction)
        {
            // A field that never reached its result keeps nothing.
            return;
        }

        if (TryHyperlinkTarget(f.Instruction.ToString(), out string? target) && target is not null)
        {
            AddLink(target, result);
        }
        else
        {
            _cur.AddRange(result);
        }
    }

    private void GatherRun(Run r)
    {
        ResolvedRunProperties rp = _doc.Styles.ResolveRun(r);
        bool Direct(string key) => rp.Get(key) is { IsOn: true } prop && prop.Origin.Source is PropertySource.DirectFormatting or PropertySource.CharacterStyle;
        bool bold = Direct("b") && !_headerRow;
        bool italic = Direct("i");
        bool strike = Direct("strike") || Direct("dstrike");
        string? font = rp.Fonts.Ascii;
        string? styleName = r.StyleId is null ? null : _doc.Styles.Find(r.StyleId)?.Name;
        bool code = (font is not null && IsMonospace(font)) || (styleName is not null && (styleName.Contains("code", StringComparison.OrdinalIgnoreCase) || styleName.Contains("verbatim", StringComparison.OrdinalIgnoreCase)));
        bool nonText = false;
        if (rp.Get("u") is { } u && u.Value is not (null or "none") && u.Origin.Source is PropertySource.DirectFormatting or PropertySource.CharacterStyle && r.StyleId != "Hyperlink")
        {
            nonText = true;
        }

        if (rp.Get("vertAlign") is { Value: "superscript" or "subscript" })
        {
            nonText = true;
        }

        if (nonText)
        {
            _loss.Report("loss.markdown-formatting", "character formatting", 1, "Underline, superscript, subscript, colours, highlighting and fonts have no Markdown form and were not written.");
        }

        var text = new StringBuilder();
        void FlushText()
        {
            if (text.Length > 0)
            {
                if (_fields.Count == 0 || !_fields.Peek().InInstruction)
                {
                    _cur.Add(new TextIt(text.ToString(), bold, italic, strike, code));
                }

                text.Clear();
            }
        }

        foreach (MarkupNode c in r.Markup.Node.ChildElements)
        {
            if (c.NamespaceUri is not (W or WStrict))
            {
                if (c.LocalNameString == "AlternateContent")
                {
                    FlushText();
                    Drawing(c);
                }

                continue;
            }

            switch (c.LocalNameString)
            {
                case "fldChar":
                    FlushText();
                    switch (A(c, "fldCharType"))
                    {
                        case "begin":
                            BeginField();
                            break;
                        case "separate":
                            if (_fields.Count > 0)
                            {
                                FieldState f = _fields.Peek();
                                f.InInstruction = false;
                                _cur = [];
                            }

                            break;
                        case "end":
                            if (_fields.Count > 0)
                            {
                                EndField();
                            }

                            break;
                    }

                    continue;
                case "instrText" or "delInstrText":
                    if (_fields.Count > 0 && _fields.Peek().InInstruction)
                    {
                        _fields.Peek().Instruction.Append(c.InnerText);
                    }

                    continue;
            }

            if (_fields.Count > 0 && _fields.Peek().InInstruction)
            {
                continue;
            }

            switch (c.LocalNameString)
            {
                case "t":
                    text.Append(c.InnerText);
                    break;
                case "tab" or "ptab":
                    text.Append('\t');
                    break;
                case "noBreakHyphen":
                    text.Append('-');
                    break;
                case "br":
                    if (A(c, "type") is "page" or "column")
                    {
                        // Markdown has no page or column break; a space keeps the words either side apart.
                        text.Append(' ');
                        break;
                    }

                    FlushText();
                    _cur.Add(new BreakIt());
                    break;
                case "cr":
                    FlushText();
                    _cur.Add(new BreakIt());
                    break;
                case "footnoteReference":
                    FlushText();
                    NoteReference(c, endnote: false);
                    break;
                case "endnoteReference":
                    FlushText();
                    NoteReference(c, endnote: true);
                    break;
                case "drawing" or "pict" or "object":
                    FlushText();
                    Drawing(c);
                    break;
                case "commentReference":
                    _loss.Report("loss.markdown-comment", "comments", 1, "Comments have no Markdown form and were left out.");
                    break;
            }
        }

        FlushText();
    }

    private static bool IsMonospace(string font) =>
        font.Contains("Consolas", StringComparison.OrdinalIgnoreCase) || font.Contains("Courier", StringComparison.OrdinalIgnoreCase) || font.Contains("Mono", StringComparison.OrdinalIgnoreCase)
        || font.Contains("Lucida Console", StringComparison.OrdinalIgnoreCase) || font.Contains("Menlo", StringComparison.OrdinalIgnoreCase);

    private void NoteReference(MarkupNode reference, bool endnote)
    {
        if (!long.TryParse(A(reference, "id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id))
        {
            return;
        }

        Note? note = (endnote ? _doc.Endnotes : _doc.Footnotes).Find(id);
        if (note is null)
        {
            return;
        }

        string key = (endnote ? "e" : "f") + id.ToString(CultureInfo.InvariantCulture);
        if (!_noteLabels.TryGetValue(key, out string? label))
        {
            label = (_notes.Count + 1).ToString(CultureInfo.InvariantCulture);
            _noteLabels[key] = label;
            _notes.Add((label, note));
            if (endnote)
            {
                _loss.Report("loss.markdown-endnote", "endnotes", 1, "Endnotes were written as footnotes.");
            }
        }

        _cur.Add(new RawIt("[^" + label + "]"));
    }

    // ---- pictures ---------------------------------------------------------------------------------------------------------------

    private void Drawing(MarkupNode node)
    {
        if (node.LocalNameString == "AlternateContent")
        {
            MarkupNode pick = default;
            foreach (MarkupNode k in node.ChildElements)
            {
                if (k.LocalNameString == "Choice")
                {
                    pick = k;
                    break;
                }

                if (k.LocalNameString == "Fallback" && pick.IsNull)
                {
                    pick = k;
                }
            }

            if (!pick.IsNull)
            {
                foreach (MarkupNode k in pick.ChildElements)
                {
                    Drawing(k);
                }
            }

            return;
        }

        string? embed = null;
        string? descr = null;
        bool shape = false;
        foreach (MarkupNode d in Descendants(node))
        {
            switch (d.LocalNameString)
            {
                case "blip":
                    embed ??= RA(d, "embed");
                    break;
                case "imagedata":
                    embed ??= RA(d, "id");
                    break;
                case "docPr":
                    descr ??= d.GetAttribute("descr") ?? d.GetAttribute("title") ?? d.GetAttribute("name");
                    break;
                case "wsp" or "chart" or "txbxContent" or "dgm" or "relIds" or "oleObj":
                    shape = true;
                    break;
            }
        }

        if (embed is null || FindRelationshipTarget(embed) is not { } part)
        {
            _loss.Report("loss.markdown-drawing", "drawings", 1, "Shapes, text boxes, charts and diagrams have no Markdown form and were left out.");
            return;
        }

        _ = shape;
        string ext = Path.GetExtension(part.Name).TrimStart('.').ToLowerInvariant();
        if (ext.Length == 0)
        {
            ext = "bin";
        }

        string name = "image" + (++_imageCount).ToString(CultureInfo.InvariantCulture) + "." + ext;
        string? dest;
        if (_options.ImageSink is { } sink)
        {
            dest = sink(name, part.ContentType, part.GetBytes());
            if (string.IsNullOrEmpty(dest))
            {
                _loss.Report("loss.markdown-image", "pictures", 1, "A picture the image sink declined was left out.");
                return;
            }
        }
        else
        {
            dest = "media/" + name;
            _loss.Report("loss.markdown-image-bytes", "picture files", 1, "Pictures are written as links to media/imageN.ext; their bytes are not written unless an image sink is given.");
        }

        string alt = MarkdownWriting.EscapeText((descr ?? string.Empty).Replace('\n', ' '), false, false);
        _cur.Add(new RawIt("![" + alt + "](" + FormatDestination(dest) + ")"));
    }

    private IPackagePart? FindRelationshipTarget(string relId)
    {
        foreach (Relationship r in _doc.Package.GetRelationships(_part))
        {
            if (r.Id == relId && r.TargetMode == RelationshipTargetMode.Internal && PartUri.TryResolve(new PartUri(_part), r.Target, out PartUri uri))
            {
                return _doc.Package.FindPart(uri.Value);
            }
        }

        return null;
    }

    // ---- emitting ---------------------------------------------------------------------------------------------------------------

    private static bool IsMarkdownSpace(char c) => c is ' ' or '\t' or '\u00A0';

    private static string Marker(char kind) => kind switch { '~' => "~~", 'b' => "**", _ => "*" };

    // "!" right before a link or a footnote reference would make it a picture, and "^" an inline footnote to readers that have them, which frees the
    // link's destination to be read as text of its own.
    private static void EscapeBeforeBracket(StringBuilder sb, string pendingSpace)
    {
        if (pendingSpace.Length == 0 && sb.Length > 0 && sb[^1] is '!' or '^' && !(sb.Length > 1 && sb[^2] == '\\'))
        {
            sb.Insert(sb.Length - 1, '\\');
        }
    }

    private static bool IsBlank(List<It> items) =>
        items.TrueForAll(static it => (it is TextIt { Code: false } t && t.Text.All(IsMarkdownSpace)) || it is TextIt { Text.Length: 0 } || (it is LinkIt l && IsBlank(l.Inner)));

    // Spaces between stretches are written as spaces: a line end there would start a new block.
    private static string Flat(string space) => space.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');

    private static void EmitItems(List<It> items, StringBuilder sb, ref bool lineStart, bool inTable, bool heading)
    {
        // Adjacent text with the same formatting is one stretch, so that emphasis markers are written once.
        var merged = new List<It>();
        foreach (It it in items)
        {
            // What prints nothing must not stand between two stretches of code: their backtick fences would run together.
            if (it is TextIt { Text.Length: 0 } || (it is LinkIt empty && IsBlank(empty.Inner)))
            {
                continue;
            }

            if (it is TextIt t && merged.Count > 0 && merged[^1] is TextIt prev && prev.SameFormat(t))
            {
                merged[^1] = new TextIt(prev.Text + t.Text, t.Bold, t.Italic, t.Strike, t.Code);
            }
            else
            {
                merged.Add(it);
            }
        }

        var active = new List<char>();
        string pendingSpace = string.Empty;

        // Where the last footnote reference ends: "(" right after it would make it a link, ":" a link definition.
        int noteEnd = -1;

        void CloseTo(int keep)
        {
            for (int i = active.Count - 1; i >= keep; i--)
            {
                sb.Append(Marker(active[i]));
            }

            active.RemoveRange(keep, active.Count - keep);
        }

        foreach (It it in merged)
        {
            switch (it)
            {
                case TextIt t:
                    {
                        string text = t.Text;
                        var wanted = new List<char>(3);
                        if (t.Strike)
                        {
                            wanted.Add('~');
                        }

                        if (t.Bold)
                        {
                            wanted.Add('b');
                        }

                        if (t.Italic)
                        {
                            wanted.Add('i');
                        }

                        int lead = 0;
                        while (!t.Code && lead < text.Length && IsMarkdownSpace(text[lead]))
                        {
                            lead++;
                        }

                        if (lead == text.Length)
                        {
                            pendingSpace += Flat(text);
                            break;
                        }

                        int end = text.Length;
                        while (!t.Code && IsMarkdownSpace(text[end - 1]))
                        {
                            end--;
                        }

                        string core = text[lead..end];
                        string trail = end < text.Length ? Flat(text[end..]) : string.Empty;
                        string leadSpace = lead > 0 ? Flat(text[..lead]) : string.Empty;

                        int common = 0;
                        while (common < active.Count && common < wanted.Count && active[common] == wanted[common])
                        {
                            common++;
                        }

                        CloseTo(common);
                        sb.Append(pendingSpace).Append(leadSpace);
                        for (int i = common; i < wanted.Count; i++)
                        {
                            sb.Append(Marker(wanted[i]));
                            active.Add(wanted[i]);
                        }

                        if (t.Code)
                        {
                            sb.Append(inTable ? CellCodeSpan(text) : CodeSpan(text));
                            lineStart = false;
                        }
                        else
                        {
                            string escaped = MarkdownWriting.EscapeText(core, inTable, lineStart && AtLineStart(sb));
                            if (sb.Length == noteEnd && escaped is ['(' or ':', ..])
                            {
                                sb.Append('\\');
                            }

                            sb.Append(escaped);
                            lineStart = false;
                        }

                        pendingSpace = trail;
                        break;
                    }

                case BreakIt:
                    CloseTo(0);
                    pendingSpace = string.Empty;
                    sb.Append(inTable ? "<br>" : heading ? " " : "\\\n");
                    lineStart = true;
                    break;
                case RawIt raw:
                    CloseTo(0);
                    // A bare bar would split the table cell and leave the rest of the picture's text to be read as Markdown of its own.
                    if (raw.Markdown.StartsWith("[^", StringComparison.Ordinal))
                    {
                        EscapeBeforeBracket(sb, pendingSpace);
                    }

                    sb.Append(pendingSpace).Append(inTable ? raw.Markdown.Replace("|", "\\|", StringComparison.Ordinal) : raw.Markdown);
                    pendingSpace = string.Empty;
                    lineStart = false;
                    noteEnd = raw.Markdown.StartsWith("[^", StringComparison.Ordinal) ? sb.Length : -1;
                    break;
                case LinkIt link:
                    {
                        CloseTo(0);
                        var inner = new StringBuilder();
                        bool innerStart = false;
                        EmitItems(link.Inner, inner, ref innerStart, inTable, heading);
                        string label = inner.ToString().Trim(' ');
                        if (label.Length == 0)
                        {
                            break;
                        }

                        EscapeBeforeBracket(sb, pendingSpace);
                        sb.Append(pendingSpace);

                        if (link.Inner.Count == 1 && link.Inner[0] is TextIt only && only.Text == link.Url && !only.Bold && !only.Italic && !only.Strike && !only.Code && IsAbsoluteUri(link.Url) && !HoldsReference(link.Url) && !(inTable && link.Url.Contains('|', StringComparison.Ordinal)))
                        {
                            // The text is the address: an autolink says that in one piece.
                            sb.Append('<').Append(link.Url).Append('>');
                        }
                        else
                        {
                            string destination = FormatDestination(link.Url);
                            sb.Append('[').Append(label).Append("](").Append(inTable ? destination.Replace("|", "\\|", StringComparison.Ordinal) : destination).Append(')');
                        }
                        pendingSpace = string.Empty;
                        lineStart = false;
                        break;
                    }
            }
        }

        CloseTo(0);
        sb.Append(pendingSpace);
    }

    // A scheme of two or more characters, a colon, and nothing a CommonMark autolink cannot hold (CommonMark 0.31.2 §6.5).
    private static bool IsAbsoluteUri(string url)
    {
        int colon = url.IndexOf(':', StringComparison.Ordinal);
        if (colon < 2 || colon > 32 || !char.IsAsciiLetter(url[0]))
        {
            return false;
        }

        for (int i = 0; i < colon; i++)
        {
            if (!(char.IsAsciiLetterOrDigit(url[i]) || url[i] is '+' or '.' or '-'))
            {
                return false;
            }
        }

        return url.AsSpan(colon + 1).IndexOfAnyInRange('\0', ' ') < 0 && url.AsSpan().IndexOfAny('<', '>') < 0;
    }

    internal static bool HoldsReference(string text)
    {
        for (int i = text.IndexOf('&', StringComparison.Ordinal); i >= 0; i = text.IndexOf('&', i + 1))
        {
            if (StartsReference(text, i))
            {
                return true;
            }
        }

        return false;
    }

    // Spaces before a block marker do not stop it being one (CommonMark 0.31.2 §4), so they do not count.
    private static bool AtLineStart(StringBuilder sb)
    {
        int i = sb.Length - 1;
        while (i >= 0 && sb[i] is ' ' or '\t')
        {
            i--;
        }

        return i < 0 || sb[i] == '\n';
    }

    private static readonly System.Buffers.SearchValues<char> s_delimiterRow = System.Buffers.SearchValues.Create(" \t\v\f|:-");

    // GFM reads a line of bars, colons, hyphens and spaces as the delimiter row of a table whose header is the line before, and splits that line at
    // its bars even inside code. A hyphen with a backslash keeps a line of the paragraph from being one.
    private static string GuardTableRows(string markdown)
    {
        if (!markdown.Contains('\n', StringComparison.Ordinal))
        {
            return markdown;
        }

        string[] lines = markdown.Split('\n');
        for (int i = 1; i < lines.Length; i++)
        {
            int hyphen = lines[i].IndexOf('-', StringComparison.Ordinal);
            if (hyphen >= 0 && !lines[i].AsSpan().ContainsAnyExcept(s_delimiterRow))
            {
                lines[i] = lines[i].Insert(hyphen, "\\");
            }
        }

        return string.Join('\n', lines);
    }

    // A reader with dollar math on pairs one "$" of a stretch of inline content with a later one and reads what follows the second as Markdown. That
    // matters where the second can sit inside a code span, a link destination or an autolink; where it sits in a link's label and the first does not
    // (the pair takes the "[" with it, and the destination is read as text); or where the first sits in a picture's alternative text (the pair would
    // give the picture the address of a later link). Each "$" outside code, autolinks and link destinations is then escaped, which
    // reads the same without math.
    private static string GuardDollars(string markdown)
    {
        if (!markdown.Contains('$', StringComparison.Ordinal) || !(HoldsCodeSpan(markdown) || DollarsCouldPair(markdown)))
        {
            return markdown;
        }

        var sb = new StringBuilder(markdown.Length + 8);
        for (int i = 0; i < markdown.Length; i++)
        {
            int end = i;
            char c = markdown[i];
            if (c == '\\')
            {
                end = Math.Min(i + 1, markdown.Length - 1);
            }
            else if (c == '`')
            {
                end = CodeSpanEnd(markdown, i);
            }
            else if (c == '<')
            {
                // No escape works inside an autolink, so one that ends in a backslash still ends at its ">".
                int close = markdown.IndexOf('>', i + 1);
                end = close < 0 ? markdown.Length - 1 : close;
            }
            else if (c == ']' && i + 1 < markdown.Length && markdown[i + 1] == '(')
            {
                end = DestinationEnd(markdown, i);
            }
            else if (c == '$')
            {
                sb.Append('\\');
            }

            sb.Append(markdown, i, end - i + 1);
            i = end;
        }

        return sb.ToString();
    }

    // A "$" followed by one in a destination or autolink, one outside brackets followed by one inside them, or one in alternative text followed by
    // any other.
    private static bool DollarsCouldPair(string markdown)
    {
        bool inText = false;
        bool inAlternative = false;
        bool picture = false;
        bool outside = false;
        int brackets = 0;
        for (int i = 0; i < markdown.Length; i++)
        {
            char c = markdown[i];
            int end = i;
            if (c == '\\')
            {
                i++;
                continue;
            }

            if (c == '!' && i + 1 < markdown.Length && markdown[i + 1] == '[')
            {
                picture = true;
            }
            else if (c == '[')
            {
                brackets++;
            }
            else if (c == '<')
            {
                int close = markdown.IndexOf('>', i + 1);
                end = close < 0 ? markdown.Length - 1 : close;
            }
            else if (c == ']' && i + 1 < markdown.Length && markdown[i + 1] == '(')
            {
                picture = false;
                brackets--;
                end = DestinationEnd(markdown, i);
            }
            else if (c == ']')
            {
                brackets--;
            }
            else if (c == '$')
            {
                if (inAlternative || (outside && brackets > 0))
                {
                    return true;
                }

                inAlternative |= picture;
                inText |= !picture;
                outside |= brackets <= 0;
            }

            if (end > i && (inText || inAlternative) && markdown.AsSpan(i, end - i + 1).Contains('$'))
            {
                return true;
            }

            i = end;
        }

        return false;
    }

    // The ")" that closes the destination after the "](" at "at".
    private static int DestinationEnd(string markdown, int at)
    {
        int from = at + 2 < markdown.Length && markdown[at + 2] == '<' ? Closing(markdown, at + 3, '>') + 1 : at + 2;
        return Closing(markdown, from, ')');
    }

    private static bool HoldsCodeSpan(string markdown)
    {
        for (int i = 0; i < markdown.Length; i++)
        {
            if (markdown[i] == '\\')
            {
                i++;
            }
            else if (markdown[i] == '`')
            {
                return true;
            }
        }

        return false;
    }

    // The last character of the code span that opens at "at": the next run of as many backticks, or the opening run itself when there is none.
    private static int CodeSpanEnd(string markdown, int at)
    {
        int i = at;
        while (i < markdown.Length && markdown[i] == '`')
        {
            i++;
        }

        int length = i - at;
        int open = i - 1;
        while (i < markdown.Length)
        {
            int start = i;
            while (i < markdown.Length && markdown[i] == '`')
            {
                i++;
            }

            if (i - start == length)
            {
                return i - 1;
            }

            if (i == start)
            {
                i++;
            }
        }

        return open;
    }

    // The first "wanted" from "from" that no backslash escapes, or the last character.
    private static int Closing(string markdown, int from, char wanted)
    {
        for (int i = from; i < markdown.Length; i++)
        {
            if (markdown[i] == '\\')
            {
                i++;
            }
            else if (markdown[i] == wanted)
            {
                return i;
            }
        }

        return markdown.Length - 1;
    }

    // Inside a table a bar is escaped even in code (GFM tables), or the rest of the code would be read as Markdown. A bar that already has a
    // backslash before it cannot be escaped there, because the two backslashes would pair up: it is written between two code spans.
    private static string CellCodeSpan(string text)
    {
        var sb = new StringBuilder(text.Length + 8);
        int start = 0;
        for (int bar = text.IndexOf("\\|", StringComparison.Ordinal); bar >= 0; bar = text.IndexOf("\\|", start, StringComparison.Ordinal))
        {
            sb.Append(CodeSpan(text[start..(bar + 1)]).Replace("|", "\\|", StringComparison.Ordinal)).Append("\\|");
            start = bar + 2;
        }

        if (start < text.Length)
        {
            sb.Append(CodeSpan(text[start..]).Replace("|", "\\|", StringComparison.Ordinal));
        }

        return sb.ToString();
    }

    private static string CodeSpan(string text)
    {
        text = text.Replace('\r', ' ').Replace('\n', ' ');
        int longest = 0;
        int run = 0;
        foreach (char ch in text)
        {
            run = ch == '`' ? run + 1 : 0;
            longest = Math.Max(longest, run);
        }

        string fence = new('`', longest + 1);
        bool pad = text.StartsWith('`') || text.EndsWith('`') || (text.StartsWith(' ') && text.EndsWith(' ') && text.Trim().Length > 0);
        return fence + (pad ? " " : string.Empty) + text + (pad ? " " : string.Empty) + fence;
    }

    // A destination with a space is written in angle brackets; any other one plainly, with parentheses escaped (CommonMark 0.31.2 §6.3). A backslash
    // and a backtick are escaped in both forms. An ampersand that would read as a character reference (§2.5) is written as &amp;, not with a
    // backslash, because some readers decode references before they remove backslashes.
    private static string FormatDestination(string url)
    {
        url = url.Replace("\r", string.Empty, StringComparison.Ordinal).Replace("\n", string.Empty, StringComparison.Ordinal).Replace("\t", "%09", StringComparison.Ordinal);
        bool angle = url.Contains(' ', StringComparison.Ordinal);
        var sb = new StringBuilder(url.Length + 2);
        if (angle)
        {
            sb.Append('<');
        }

        for (int i = 0; i < url.Length; i++)
        {
            char ch = url[i];
            if (ch == '&' && StartsReference(url, i))
            {
                sb.Append("&amp;");
                continue;
            }

            if (ch is '\\' or '<' or '`' || (angle ? ch is '>' : ch is '(' or ')'))
            {
                sb.Append('\\');
            }

            sb.Append(ch);
        }

        if (angle)
        {
            sb.Append('>');
        }

        return sb.ToString();
    }

    internal static bool StartsReference(string text, int at)
    {
        int i = at + 1;
        if (i < text.Length && text[i] == '#')
        {
            i++;
        }

        int first = i;
        while (i < text.Length && char.IsAsciiLetterOrDigit(text[i]))
        {
            i++;
        }

        return i > first && i < text.Length && text[i] == ';';
    }
}
