using System.Linq;
using System.Globalization;
using System.Text;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Redaction;

// What the regions of a plan take out, found from the file before and after they ran and from the regions themselves, not from anything
// the removal reports. A region has to name something that is there, leave nothing of it, and everything it took out is searched for in
// the written file.
internal static partial class RegionResidue
{
    private sealed record Package(Dictionary<string, CheckNode> Parts, Dictionary<string, List<(string Id, string Type, string Target, bool External)>> Relationships,
        List<(string Name, byte[] Data)> Other)
    {
        private CheckPackageFacts? _facts;

        // What the package says about its own text: shared strings, styles, list labels and cell formats.
        public CheckPackageFacts Facts
        {
            get
            {
                if (_facts is null)
                {
                    _facts = new CheckPackageFacts();
                    CheckPackageFacts.Collect([.. Parts.Select(static x => (x.Key, x.Value))], _facts, new CheckTerms([], OfficeLimits.Default));
                }

                return _facts;
            }
        }

        public List<(string Id, string Type, string Target, bool External)> From(string part) => Relationships.GetValueOrDefault(part) ?? [];

        public string? Main => From(string.Empty).FirstOrDefault(static r => r.Type.EndsWith("/officeDocument", StringComparison.Ordinal)).Target;

        public string? Target(string part, string? id) => id is null ? null : From(part).FirstOrDefault(r => r.Id == id && !r.External).Target;
    }

    // What a region names: the text in it, and whether anything at all is there.
    private sealed class Target
    {
        public List<string> Values { get; } = [];

        public bool Found { get; set; }

        public bool HasContent { get; set; }

        // Something in it is shown in words that are not worked out.
        public bool Unshown { get; set; }
    }

    // before and after are the package on either side of the regions.
    public static CheckTerms.Removed Check(byte[] before, byte[] after, IReadOnlyList<RedactionRegion> regions, OfficeLimits limits, RedactionReport report)
    {
        var removed = new CheckTerms.Removed();
        try
        {
            var read = new Dictionary<string, (byte[], CheckNode)>(StringComparer.Ordinal);
            Package first = Read(before, limits, read);
            Package second = Read(after, limits, read);
            read.Clear();
            foreach (RedactionRegion region in regions)
            {
                string name = Describe(region);
                Target target = Resolve(first, region);
                if (!target.Found)
                {
                    report.Unchecked("redaction.region-empty", name, "The region names something that is not there, or not all of it is; nothing shows that what was meant is gone.");
                    continue;
                }

                if (target.Unshown)
                {
                    report.Unchecked("redaction.unrecognised", name, UnshownMessage);
                }

                if (!target.HasContent)
                {
                    report.Unchecked("redaction.region-empty", name, "The region holds nothing, so it removed nothing.");
                    continue;
                }

                foreach (string value in target.Values.Where(static v => !v.StartsWith('\0')))
                {
                    removed.Add(value);
                }

                if (LeftIn(first, second, region))
                {
                    report.Unchecked("redaction.region-text-remains", name, "Content is still inside the region after it was applied.");
                }
            }

            // Whatever else went with the regions: notes, comments, chart values, embedded files and so on.
            Dictionary<string, int> left = Count(second, first, limits);
            foreach ((string value, int count) in Count(first, second, limits))
            {
                if (left.GetValueOrDefault(value) >= count)
                {
                    continue;
                }

                if (value.StartsWith(Unreadable, StringComparison.Ordinal))
                {
                    report.Unchecked("redaction.unrecognised", "/", "A region removed " + value.Split('\0')[2] + " that cannot be read, so copies of its text cannot be looked for.");
                }
                else if (value.StartsWith(InWords, StringComparison.Ordinal))
                {
                    report.Unchecked("redaction.unrecognised", "/", UnshownMessage);
                }
                else
                {
                    removed.Add(value);
                }
            }
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            report.Unchecked("redaction.region-empty", "/", "What the regions removed could not be worked out (" + e.GetType().Name + ").");
        }

        return removed;
    }

    private static string Describe(RedactionRegion region) => region switch
    {
        ParagraphRegion p => string.Create(CultureInfo.InvariantCulture, $"paragraphs {p.First} to {p.Last}"),
        CellRangeRegion c => "cells " + c.Range + " of a sheet",
        ShapeRegion s => string.Create(CultureInfo.InvariantCulture, $"a shape on slide {s.SlideNumber}"),
        SlideRegion s => string.Create(CultureInfo.InvariantCulture, $"slide {s.SlideNumber}"),
        _ => region.GetType().Name,
    };

    // A part that the regions left as it was is read once and shared.
    private static Package Read(byte[] file, OfficeLimits limits, Dictionary<string, (byte[] Data, CheckNode Root)> read)
    {
        long budget = limits.MaxTotalUncompressedSize;
        var parts = new Dictionary<string, CheckNode>(StringComparer.OrdinalIgnoreCase);
        var relationships = new Dictionary<string, List<(string, string, string, bool)>>(StringComparer.OrdinalIgnoreCase);
        var asides = new List<string>();
        var others = new List<(string, byte[])>();
        foreach (CheckZip.Entry entry in CheckZip.Read(file, limits, ref budget, static (_, _) => { }, static _ => { }))
        {
            // A part is what its content and its relationships say it is, whatever it is called.
            if (!(entry.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || entry.Name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)
                || entry.Name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase) || StartsLikeXml(entry.Data)))
            {
                others.Add((entry.Name, entry.Data));
                continue;
            }

            CheckNode root;
            if (read.TryGetValue(entry.Name, out (byte[] Data, CheckNode Root) earlier) && earlier.Data.AsSpan().SequenceEqual(entry.Data))
            {
                root = earlier.Root;
            }
            else
            {
                try
                {
                    root = CheckNode.Parse(entry.Data, limits, asides);
                }
                catch (Exception e) when (e is FormatException or Markup.Xml.XmlSyntaxException or ArgumentException)
                {
                    others.Add((entry.Name, entry.Data));
                    continue;
                }

                asides.Clear();
                read.TryAdd(entry.Name, (entry.Data, root));
            }

            if (!entry.Name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                parts[entry.Name] = root;
                continue;
            }

            int folder = entry.Name.LastIndexOf("_rels/", StringComparison.Ordinal);
            string source = folder < 0 ? string.Empty : entry.Name[..folder] + entry.Name[(folder + 6)..^5];
            string directory = folder > 0 ? entry.Name[..folder] : string.Empty;
            var list = new List<(string, string, string, bool)>();
            foreach (CheckNode r in root.Elements)
            {
                bool external = r.Attribute("TargetMode") == "External";
                string target = r.Attribute("Target") ?? string.Empty;
                list.Add((r.Attribute("Id") ?? string.Empty, r.Attribute("Type") ?? string.Empty, external ? target : Join(directory, target), external));
            }

            relationships[source] = list;
        }

        return new Package(parts, relationships, others);
    }

    private static bool StartsLikeXml(ReadOnlySpan<byte> data)
    {
        if (data.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE]) || data.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF]))
        {
            return true;
        }

        if (data.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]))
        {
            data = data[3..];
        }

        data = data.TrimStart(" \t\r\n"u8);
        return data.Length > 0 && (data[0] == (byte)'<' || data[0] == 0);
    }

    private static string Join(string directory, string target)
    {
        var parts = new List<string>();
        foreach (string piece in (target.StartsWith('/') ? target : directory + target).Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (piece == ".." && parts.Count > 0)
            {
                parts.RemoveAt(parts.Count - 1);
            }
            else if (piece is not ("." or ".."))
            {
                parts.Add(piece);
            }
        }

        return Uri.UnescapeDataString(string.Join('/', parts));
    }

    // Text as content: runs joined into their paragraph or string, other element text by itself, and the attributes people write in.
    private static void Values(CheckNode node, Package package, List<string> values)
    {
        var stack = new Stack<CheckNode>();
        stack.Push(node);
        var sb = new StringBuilder();
        var sheet = new SheetFormats([]);
        var chart = new ChartFormats([], false);
        while (stack.TryPop(out CheckNode? e))
        {
            // What applies to everything below is taken where the sheet or the chart begins.
            if (e.Name == "worksheet" && e.Family == CheckVocabulary.Sml)
            {
                sheet = SheetFormats.Of(e, package.Facts);
            }
            else if (e.Name == "chartSpace")
            {
                chart = ChartFormats.Of(e);
            }

            Given(e, values);
            ChartNumbers(e, chart, values);

            foreach ((string _, string name, string value) in e.Attributes ?? [])
            {
                if (name is "descr" or "title" or "tooltip" or "display" or "lastValue" or "string" or "prompt" or "error")
                {
                    values.Add(value);
                }
            }

            if (e.Name == "fldSimple" && e.Attribute("instr") is { } simple)
            {
                FieldArguments(simple, values);
            }

            bool paragraph = e.Name is "p" or "si" or "is";
            if (paragraph)
            {
                sb.Clear();
                foreach (CheckNode t in e.Descendants())
                {
                    if (t.Name is "t" or "delText" && t != e)
                    {
                        sb.Append(t.OwnText());
                    }
                }

                values.Add(sb.ToString());
                Instructions(e, values);

                // And as it reads: with its tabs, line breaks and symbols, its tracked changes either way, and without what stands
                // beside the text (ruby, phonetics, a text box anchored in it).
                if (e.Family is CheckVocabulary.Wml or CheckVocabulary.Dml or CheckVocabulary.Sml)
                {
                    CheckXml.Readings(e, package.Facts, values);
                }
            }
            else if (CheckVocabulary.IsFormula(e.Name) && e.Family is CheckVocabulary.Sml or CheckVocabulary.Chart or "x-ext")
            {
                values.AddRange(CheckVocabulary.Quoted(e.OwnText()));
            }
            else if (e.Name is not ("t" or "delText" or "instrText" or "delInstrText") && !CheckVocabulary.IsBookkeeping(e.Ns, e.Name) && !(e.Name is "v" && e.Attribute("t") is not null)
                && !IsSetting(e))
            {
                values.Add(e.OwnText());
            }

            // What a legacy drawing says of a control or a comment besides its text is how it is laid out and behaves.
            if (e.Name == "ClientData" && e.Ns == "urn:schemas-microsoft-com:office:excel")
            {
                continue;
            }

            foreach (CheckNode child in e.Elements)
            {
                // A cell's stored value is read with its type, below, not as bare text.
                if (child.Name == "c" && e.Name == "row")
                {
                    if (child.Attribute("t") != "s" && child.Child("v") is { } v)
                    {
                        values.Add(v.OwnText());
                    }

                    CellShown(child, package.Facts, sheet, values);

                    foreach (CheckNode other in child.Elements.Where(static c => c.Name != "v"))
                    {
                        stack.Push(other);
                    }
                }
                else
                {
                    stack.Push(child);
                }
            }
        }
    }

    // Element text that the file format reads and no reader is shown: positions, identifiers of styles, what an animation moves and
    // how a chart writes its numbers.
    private static bool IsSetting(CheckNode e)
    {
        string text = e.OwnText();
        return (e.Name == "align" && e.Ns.EndsWith("wordprocessingDrawing", StringComparison.Ordinal))
            || e.Name is "sqref" or "attrName" or "formatCode"
            || Guid.TryParseExact(text, "B", out _);
    }

    // The instructions of the complex fields in a paragraph, each put together from its runs.
    private static void Instructions(CheckNode paragraph, List<string> values)
    {
        var open = new Stack<StringBuilder>();
        var outside = new StringBuilder();
        foreach (CheckNode e in paragraph.Descendants())
        {
            if (e.Name == "fldChar" && e.Attribute("fldCharType") is "begin")
            {
                open.Push(new StringBuilder());
            }
            else if (e.Name == "fldChar" && e.Attribute("fldCharType") is "end" && open.TryPop(out StringBuilder? done))
            {
                FieldArguments(done.ToString(), values);
            }
            else if (e.Name is "instrText" or "delInstrText")
            {
                (open.TryPeek(out StringBuilder? current) ? current : outside).Append(e.OwnText());
            }
        }

        foreach (StringBuilder rest in open.Append(outside))
        {
            FieldArguments(rest.ToString(), values);
        }
    }

    // ECMA-376 Part 1 17.16: the keyword and the switches say how a field behaves; what it is given (a link address, a prompt, the
    // texts to choose from) is content. The fields left out here are given names of bookmarks, styles, properties and sequences.
    private static void FieldArguments(string instruction, List<string> values)
    {
        var words = new List<string>();
        for (int i = 0; i < instruction.Length; i++)
        {
            if (char.IsWhiteSpace(instruction[i]))
            {
                continue;
            }

            var word = new StringBuilder();
            if (instruction[i] == '"')
            {
                for (i++; i < instruction.Length && instruction[i] != '"'; i++)
                {
                    if (instruction[i] == '\\' && i + 1 < instruction.Length)
                    {
                        i++;
                    }

                    word.Append(instruction[i]);
                }
            }
            else
            {
                for (; i < instruction.Length && !char.IsWhiteSpace(instruction[i]); i++)
                {
                    word.Append(instruction[i]);
                }
            }

            words.Add(word.ToString());
        }

        if (words.Count < 2 || words[0].ToUpperInvariant() is "PAGE" or "NUMPAGES" or "SECTION" or "SECTIONPAGES" or "REF" or "PAGEREF"
            or "NOTEREF" or "SEQ" or "STYLEREF" or "TOC" or "TOA" or "SYMBOL" or "LISTNUM" or "MERGEFIELD" or "DOCPROPERTY" or "DOCVARIABLE"
            or "DATE" or "TIME" or "CREATEDATE" or "SAVEDATE" or "PRINTDATE" or "FILENAME" or "AUTHOR")
        {
            return;
        }

        for (int i = words[0].ToUpperInvariant() is "MACROBUTTON" or "GOTOBUTTON" ? 2 : 1; i < words.Count; i++)
        {
            if (words[i] is "\\*" or "\\#" or "\\@")
            {
                i++;
            }
            else if (!words[i].StartsWith('\\') && !words[i].StartsWith('_'))
            {
                values.Add(words[i]);
            }
        }
    }

    // Everything the package holds, value by value. A file in it that the other side holds too, byte for byte, is left out of both.
    private static Dictionary<string, int> Count(Package package, Package other, OfficeLimits limits)
    {
        var count = new Dictionary<string, int>(StringComparer.Ordinal);
        var values = new List<string>();
        Gather(package, values);

        var shared = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach ((string _, byte[] data) in other.Other)
        {
            string hash = Hash(data);
            shared[hash] = shared.GetValueOrDefault(hash) + 1;
        }

        foreach ((string name, byte[] data) in package.Other)
        {
            string hash = Hash(data);
            if (shared.GetValueOrDefault(hash) > 0)
            {
                shared[hash]--;
            }
            else
            {
                Content(name, data, limits, values, 0);
            }
        }

        foreach (string value in values)
        {
            if (value.Length > 0)
            {
                count[value] = count.GetValueOrDefault(value) + 1;
            }
        }

        return count;
    }

    // The extended properties list fonts, theme and slide titles again; what a region takes from them is in the region itself.
    private static void Gather(Package package, List<string> values, bool held = false)
    {
        foreach ((string name, CheckNode root) in package.Parts)
        {
            // Who made an embedded file, and when, is about the file and not part of what a region shows.
            if (!name.Equals("docProps/app.xml", StringComparison.OrdinalIgnoreCase) && !(held && name.Equals("docProps/core.xml", StringComparison.OrdinalIgnoreCase)))
            {
                Values(root, package, values);
            }
        }

        foreach (List<(string Id, string Type, string Target, bool External)> list in package.Relationships.Values)
        {
            values.AddRange(list.Where(static r => r.External).Select(static r => r.Target));
        }
    }

    private static List<CheckNode> Paragraphs(Package package)
    {
        CheckNode? body = package.Main is { } main && package.Parts.TryGetValue(main, out CheckNode? root) ? root.Child("body") : null;
        return body is null ? [] : [.. body.Descendants().Where(static e => e.Name == "p" && e.Family == CheckVocabulary.Wml)];
    }

    private static string? SheetPart(Package package, string sheet)
    {
        if (package.Main is not { } main || !package.Parts.TryGetValue(main, out CheckNode? workbook))
        {
            return null;
        }

        CheckNode? entry = workbook.Child("sheets")?.Elements.FirstOrDefault(s => string.Equals(s.Attribute("name"), sheet, StringComparison.OrdinalIgnoreCase));
        return package.Target(main, entry?.Attributes?.FirstOrDefault(static a => a.Name == "id" && a.Ns.Length > 0).Value);
    }

    private static List<string> SlideParts(Package package)
    {
        if (package.Main is not { } main || !package.Parts.TryGetValue(main, out CheckNode? presentation))
        {
            return [];
        }

        return [.. (presentation.Child("sldIdLst")?.Elements ?? [])
            .Select(s => package.Target(main, s.Attributes?.FirstOrDefault(static a => a.Name == "id" && a.Ns.Length > 0).Value) ?? string.Empty)];
    }

    private static IEnumerable<(int Row, int Column, CheckNode Cell)> Cells(CheckNode sheet, CellRangeRegion range)
    {
        int row = 0;
        foreach (CheckNode r in sheet.Child("sheetData")?.Elements ?? [])
        {
            row = CheckPackageFacts.Number(r.Attribute("r"), row + 1);
            int column = 0;
            foreach (CheckNode c in r.Elements)
            {
                column++;
                if (c.Attribute("r") is { } reference && CellRangeRegion.TryParseCell(reference, out _, out int named))
                {
                    column = named;
                }

                if (range.Contains(row, column))
                {
                    yield return (row, column, c);
                }
            }
        }
    }

    private static List<CheckNode> Shapes(CheckNode slide, ShapeRegion shape)
    {
        var found = new List<CheckNode>();
        foreach (CheckNode e in slide.Descendants())
        {
            // The naming element sits two levels under its shape: shape, non-visual properties, cNvPr.
            foreach (CheckNode properties in e.Elements)
            {
                if (properties.Child("cNvPr") is { } named
                    && (shape.Name is not null ? named.Attribute("name") == shape.Name : CheckPackageFacts.Number(named.Attribute("id"), -1) == shape.ShapeId))
                {
                    found.Add(e);
                }
            }
        }

        return found;
    }

    // Every part a slide or a shape refers to that is its own: charts, diagrams, notes, embedded data.
    private static void Referenced(Package package, string part, IEnumerable<(string Id, string Type, string Target, bool External)> start, Target target)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { part };
        var queue = new Queue<(string Id, string Type, string Target, bool External)>(start);
        while (queue.TryDequeue(out (string Id, string Type, string Target, bool External) r))
        {
            string kind = r.Type[(r.Type.LastIndexOf('/') + 1)..];
            if (r.External)
            {
                target.Values.Add(r.Target);
            }
            else if (kind is not ("slide" or "slideLayout" or "slideMaster" or "notesMaster" or "theme") && seen.Add(r.Target) && package.Parts.TryGetValue(r.Target, out CheckNode? root))
            {
                Values(root, package, target.Values);
                foreach ((string, string, string, bool) next in package.From(r.Target))
                {
                    queue.Enqueue(next);
                }
            }
        }
    }

    private static bool HasText(CheckNode node) => node.Descendants().Any(static e => e.Name is "t" or "delText" or "instrText" && e.OwnText().Any(static c => c is not ('\u2588' or ' ')));

    private static bool HasObjects(CheckNode node) => node.Descendants().Any(static e => e.Name is "drawing" or "pict" or "object" or "sym" or "oMath" or "fldSimple" or "blip" or "chart");

    private static Target Resolve(Package package, RedactionRegion region)
    {
        var target = new Target();
        switch (region)
        {
            case ParagraphRegion p:
                {
                    List<CheckNode> paragraphs = Paragraphs(package);
                    if (p.Last >= paragraphs.Count)
                    {
                        return target;
                    }

                    target.Found = true;
                    string main = package.Main!;

                    // Looked up once: a document may hold as many notes and links as paragraphs.
                    var links = new Dictionary<string, string>(StringComparer.Ordinal);
                    foreach ((string id, string _, string to, bool external) in package.From(main))
                    {
                        if (external)
                        {
                            links.TryAdd(id, to);
                        }
                    }

                    var stories = new Dictionary<string, ILookup<string?, CheckNode>>(StringComparer.Ordinal);
                    ILookup<string?, CheckNode>? Story(string kind)
                    {
                        if (!stories.TryGetValue(kind, out ILookup<string?, CheckNode>? found)
                            && package.From(main).FirstOrDefault(r => r.Type.EndsWith(kind, StringComparison.Ordinal)).Target is { } part
                            && package.Parts.TryGetValue(part, out CheckNode? notes))
                        {
                            stories[kind] = found = notes.Elements.ToLookup(static n => n.Attribute("id"));
                        }

                        return found;
                    }

                    for (int i = p.First; i <= p.Last; i++)
                    {
                        CheckNode paragraph = paragraphs[i];
                        target.HasContent |= HasText(paragraph) || HasObjects(paragraph);
                        Values(paragraph, package, target.Values);
                        foreach (CheckNode e in paragraph.Descendants())
                        {
                            string? id = e.Attribute("id");
                            string? story = e.Name switch { "commentReference" => "/comments", "footnoteReference" => "/footnotes", "endnoteReference" => "/endnotes", _ => null };
                            if (story is not null && Story(story) is { } notes)
                            {
                                foreach (CheckNode note in notes[id])
                                {
                                    Values(note, package, target.Values);
                                }
                            }

                            foreach ((string ns, string _, string value) in e.Attributes ?? [])
                            {
                                if (ns.EndsWith("relationships", StringComparison.Ordinal) && links.TryGetValue(value, out string? link))
                                {
                                    target.Values.Add(link);
                                }
                            }
                        }
                    }

                    break;
                }

            case CellRangeRegion range:
                {
                    if (SheetPart(package, range.Sheet) is not { } part || !package.Parts.TryGetValue(part, out CheckNode? sheet))
                    {
                        return target;
                    }

                    target.Found = true;
                    range = WithMerged(sheet, range);
                    CheckPackageFacts facts = package.Facts;
                    SheetFormats formats = SheetFormats.Of(sheet, facts);
                    var shown = new List<string>();
                    foreach ((int _, int _, CheckNode cell) in Cells(sheet, range))
                    {
                        string? v = cell.Child("v")?.OwnText();
                        if (cell.Child("is") is { } inline)
                        {
                            v = CheckPackageFacts.RichText(inline);
                        }
                        else if (cell.Attribute("t") == "s" && int.TryParse(v, out int index) && index >= 0 && index < facts.SharedStrings.Count)
                        {
                            v = facts.SharedStrings[index];
                        }

                        CellShown(cell, facts, formats, shown);
                        if (v is not null || cell.Child("f") is not null)
                        {
                            target.HasContent = true;
                            target.Values.Add(v ?? string.Empty);
                        }
                    }

                    foreach (string value in shown)
                    {
                        if (value.StartsWith(InWords, StringComparison.Ordinal))
                        {
                            target.Unshown = true;
                        }
                        else
                        {
                            target.Values.Add(value);
                        }
                    }

                    foreach ((string _, string type, string other, bool external) in package.From(part))
                    {
                        if (!external && (type.EndsWith("/comments", StringComparison.Ordinal) || type.EndsWith("/threadedComment", StringComparison.Ordinal))
                            && package.Parts.TryGetValue(other, out CheckNode? comments))
                        {
                            foreach (CheckNode comment in comments.Descendants().Where(static e => e.Name is "comment" or "threadedComment"))
                            {
                                if (comment.Attribute("ref") is { } at && CellRangeRegion.TryParseCell(at, out int row, out int column) && range.Contains(row, column))
                                {
                                    target.HasContent = true;
                                    Values(comment, package, target.Values);
                                }
                            }
                        }
                    }

                    foreach (CheckNode link in sheet.Child("hyperlinks")?.Elements ?? [])
                    {
                        if (CellRangeRegion.TryParse(link.Attribute("ref") ?? string.Empty, out int r1, out int c1, out int r2, out int c2) && range.Intersects(r1, c1, r2, c2))
                        {
                            Values(link, package, target.Values);
                            target.Values.Add(link.Attribute("location") ?? string.Empty);
                            target.Values.AddRange(link.Attributes?.Where(static a => a.Name == "id" && a.Ns.Length > 0)
                                .Select(a => package.From(part).FirstOrDefault(r => r.Id == a.Value).Target ?? string.Empty) ?? []);
                        }
                    }

                    break;
                }

            case ShapeRegion shape:
                {
                    List<string> slides = SlideParts(package);
                    if (shape.SlideNumber > slides.Count || !package.Parts.TryGetValue(slides[shape.SlideNumber - 1], out CheckNode? slide))
                    {
                        return target;
                    }

                    string part = slides[shape.SlideNumber - 1];
                    foreach (CheckNode found in Shapes(slide, shape))
                    {
                        target.Found = true;
                        target.HasContent = true;
                        Values(found, package, target.Values);
                        var ids = new HashSet<string>(found.Descendants().SelectMany(static e => e.Attributes ?? [])
                            .Where(static a => a.Ns.EndsWith("relationships", StringComparison.Ordinal)).Select(static a => a.Value), StringComparer.Ordinal);
                        Referenced(package, part, package.From(part).Where(r => ids.Contains(r.Id)), target);
                    }

                    break;
                }

            case SlideRegion slideRegion:
                {
                    List<string> slides = SlideParts(package);
                    if (slideRegion.SlideNumber > slides.Count || !package.Parts.TryGetValue(slides[slideRegion.SlideNumber - 1], out CheckNode? slide))
                    {
                        return target;
                    }

                    target.Found = true;
                    target.HasContent = true;
                    Values(slide, package, target.Values);
                    Referenced(package, slides[slideRegion.SlideNumber - 1], package.From(slides[slideRegion.SlideNumber - 1]), target);
                    break;
                }
        }

        return target;
    }

    // Whether the place a region names still has content in it.
    // A region takes in the whole of every merged range it touches: the text of one is held in its first cell.
    private static CellRangeRegion WithMerged(CheckNode sheet, CellRangeRegion range)
    {
        int top = range.FirstRow, left = range.FirstColumn, bottom = range.LastRow, right = range.LastColumn;
        var merged = new List<(int Top, int Left, int Bottom, int Right)>();
        foreach (CheckNode m in sheet.Child("mergeCells")?.Elements ?? [])
        {
            if (CellRangeRegion.TryParse(m.Attribute("ref") ?? string.Empty, out int r1, out int c1, out int r2, out int c2))
            {
                merged.Add((r1, c1, r2, c2));
            }
        }

        for (bool grew = true; grew;)
        {
            grew = false;
            for (int i = merged.Count - 1; i >= 0; i--)
            {
                (int r1, int c1, int r2, int c2) = merged[i];
                if (r1 <= bottom && r2 >= top && c1 <= right && c2 >= left)
                {
                    (top, left, bottom, right) = (Math.Min(top, r1), Math.Min(left, c1), Math.Max(bottom, r2), Math.Max(right, c2));
                    merged.RemoveAt(i);
                    grew = true;
                }
            }
        }

        return new CellRangeRegion(range.Sheet, Address(top, left) + ":" + Address(bottom, right));

        static string Address(int row, int column)
        {
            string letters = string.Empty;
            for (; column > 0; column = (column - 1) / 26)
            {
                letters = (char)('A' + ((column - 1) % 26)) + letters;
            }

            return letters + row.ToString(CultureInfo.InvariantCulture);
        }
    }

    // A table's header cell has to hold its column's name, so a removed one holds a numbered stand-in that the table names too.
    private static bool IsPlaceholderName(Package package, string sheet, int row, int column, string text)
    {
        const string Stem = "Redacted";
        if (!text.StartsWith(Stem, StringComparison.Ordinal) || text.Length == Stem.Length || text.Length > Stem.Length + 6 || text.AsSpan(Stem.Length).ContainsAnyExceptInRange('0', '9'))
        {
            return false;
        }

        foreach ((string _, string type, string target, bool external) in package.From(sheet))
        {
            if (!external && type.EndsWith("/table", StringComparison.Ordinal) && package.Parts.TryGetValue(target, out CheckNode? table)
                && CellRangeRegion.TryParseCell((table.Attribute("ref") ?? string.Empty).Split(':')[0], out int first, out int left) && first == row && column >= left)
            {
                List<CheckNode> columns = [.. table.Child("tableColumns")?.Elements ?? []];
                if (column - left < columns.Count && columns[column - left].Attribute("name") == text)
                {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool LeftIn(Package before, Package after, RedactionRegion region)
    {
        switch (region)
        {
            case ParagraphRegion p:
                {
                    List<CheckNode> paragraphs = Paragraphs(after);
                    List<CheckNode> earlier = Paragraphs(before);
                    if (paragraphs.Count == earlier.Count)
                    {
                        return Enumerable.Range(p.First, p.Last - p.First + 1).Any(i => HasText(paragraphs[i]) || HasObjects(paragraphs[i]));
                    }

                    // A text box removed with its paragraph takes its own paragraphs with it; the others keep their order.
                    var inner = new HashSet<CheckNode>(earlier.SelectMany(static e => e.Descendants().Where(d => d != e && d.Name == "p")));
                    var innerNow = new HashSet<CheckNode>(paragraphs.SelectMany(static e => e.Descendants().Where(d => d != e && d.Name == "p")));
                    List<CheckNode> outer = [.. earlier.Where(e => !inner.Contains(e))];
                    List<CheckNode> outerNow = [.. paragraphs.Where(e => !innerNow.Contains(e))];
                    if (outer.Count != outerNow.Count)
                    {
                        return true;
                    }

                    var chosen = new HashSet<CheckNode>(earlier.Skip(p.First).Take(p.Last - p.First + 1));
                    var covered = new HashSet<CheckNode>();
                    for (int i = 0; i < outer.Count; i++)
                    {
                        if (!chosen.Contains(outer[i]))
                        {
                            continue;
                        }

                        if (HasText(outerNow[i]) || HasObjects(outerNow[i]))
                        {
                            return true;
                        }

                        covered.UnionWith(outer[i].Descendants());
                    }

                    // A chosen paragraph inside a text box that stays cannot be found again once the count has changed.
                    return chosen.Any(c => inner.Contains(c) && !covered.Contains(c));
                }

            case CellRangeRegion range:
                return SheetPart(after, range.Sheet) is { } part && after.Parts.TryGetValue(part, out CheckNode? sheet)
                    && Cells(sheet, WithMerged(sheet, range)).Any(c => c.Cell.Child("f") is not null
                        || (c.Cell.Child("is") is { } inline && CheckPackageFacts.RichText(inline) is var text && text.Any(static x => x is not ('\u2588' or ' '))
                            && !IsPlaceholderName(after, part, c.Row, c.Column, text))
                        || (c.Cell.Child("v") is not null && c.Cell.Attribute("t") != "s"));
            case ShapeRegion shape:
                {
                    List<string> slides = SlideParts(after);
                    return shape.SlideNumber <= slides.Count && after.Parts.TryGetValue(slides[shape.SlideNumber - 1], out CheckNode? slide)
                        && Shapes(slide, shape).Any(static s => HasText(s) || HasObjects(s));
                }

            case SlideRegion slideRegion:
                {
                    List<string> slides = SlideParts(before);
                    return slideRegion.SlideNumber <= slides.Count && SlideParts(after).Contains(slides[slideRegion.SlideNumber - 1], StringComparer.OrdinalIgnoreCase)
                        && after.Parts.TryGetValue(slides[slideRegion.SlideNumber - 1], out CheckNode? slide) && HasText(slide);
                }

            default:
                return false;
        }
    }
}
