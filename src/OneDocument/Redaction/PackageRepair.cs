using System.Globalization;
using System.Linq;
using System.Security;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Redaction;

// Matches are removed from every value, whatever its place. Some places cannot hold what is left: a number cache, a number
// format's threshold, a list whose names must differ. This puts each of them right so that the file still opens. The removed
// text never comes back: a value that cannot stay goes, with the smallest element that may be left out.
internal static class PackageRepair
{
    // ECMA-376 Part 1 §18.2.20 and §22.4: a sheet name has at most 31 characters.
    private const int MaxSheetName = 31;

    public static void Run(OpcPackage package, RedactionContext ctx, string prefix)
    {
        var repair = new Repair(package, ctx, prefix);
        foreach (IPackagePart part in package.Parts.ToArray())
        {
            // Only a part that carries a mark, or lost a date, can have a place to put right.
            if (!repair.MayNeedRepair(part) || RedactionSupport.Load(package, part.Name, ctx.Limits) is not { } doc || doc.Root.IsNull)
            {
                continue;
            }

            repair.Part(part.Name, doc);
            RedactionSupport.Save(package, part.Name, doc);
        }

        repair.Workbook();
    }

    private sealed class Repair(OpcPackage package, RedactionContext ctx, string prefix)
    {
        private readonly string _mark = ctx.Plan.Options.Mark.Length == 0 ? "\u2588" : ctx.Plan.Options.Mark;
        private readonly HashSet<string> _brokenGroups = new(StringComparer.OrdinalIgnoreCase);
        private int _items;

        private bool Marked(string? value) => value is not null
            && (value.Contains(_mark, StringComparison.Ordinal) || value.Contains("REDACTED", StringComparison.Ordinal));

        private bool Changed(string part) => ctx.ChangedParts.Contains(prefix + part);

        public bool MayNeedRepair(IPackagePart part)
        {
            if (!part.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            ReadOnlySpan<byte> bytes = part.GetBytes().Span;
            return Changed(part.Name) || bytes.IndexOf(Encoding.UTF8.GetBytes(_mark)) >= 0 || bytes.IndexOf("REDACTED"u8) >= 0;
        }

        public void Part(string name, MarkupDocument doc)
        {
            // Removed after the walk, so the walk does not step off a node that is gone.
            var remove = new List<MarkupNode>();
            foreach (MarkupNode e in RedactionSupport.Descendants(doc.DocumentNode).ToArray())
            {
                switch (e.LocalNameString)
                {
                    case "pt":
                        ChartPoint(e, remove);
                        break;
                    case "max" or "min" when IsChart(e) && Attr(e, "val") is { } limit && !IsNumber(limit):
                        remove.Add(e);
                        break;
                    case "valScaling" when IsChart(e):
                        DropMarked(e, "max", "min");
                        break;
                    case "sharedItems" or "rangePr":
                        if (Marked(Attr(e, "groupInterval")))
                        {
                            _brokenGroups.Add(name);
                        }

                        DropMarked(e, "minValue", "maxValue", "minDate", "maxDate", "startNum", "endNum", "groupInterval", "startDate", "endDate");
                        break;
                    case "n" or "d" when OoxmlText.IsSmlNode(e):
                        CacheValue(e, doc.Root.LocalNameString, Changed(name));
                        break;
                    case "cfvo" when Marked(Attr(e, "val")):
                        AddOnce(remove, Ancestor(e, "cfRule"));
                        break;
                    case "top10" when Marked(Attr(e, "val")) || Marked(Attr(e, "filterVal")):
                    case "dynamicFilter" when Marked(Attr(e, "val")) || Marked(Attr(e, "maxVal")):
                        AddOnce(remove, Ancestor(e, "filterColumn"));
                        break;
                    case "schemaRef" when Marked(Attr(e, "uri")):
                        remove.Add(e);
                        break;

                    // A required date that was taken: the element cannot stand without it.
                    case "cm" or "reply" when Attr(e, "created") is null && Encoding.UTF8.GetString(e.NamespaceUriBytes).EndsWith("/powerpoint/2018/8/main", StringComparison.Ordinal):
                        remove.Add(e);
                        break;
                    case "header" when doc.Root.LocalNameString == "headers" && OoxmlText.IsSmlNode(e) && Attr(e, "dateTime") is null:
                        RevisionLog(name);
                        return;
                }
            }

            foreach (MarkupNode e in remove)
            {
                // A list that must have an entry goes with its last one.
                MarkupNode parent = e.Parent;
                e.Remove();
                while (IsSpent(parent))
                {
                    MarkupNode above = parent.Parent;
                    parent.Remove();
                    parent = above;
                }
            }
        }

        private static bool IsSpent(MarkupNode list) => list.LocalNameString switch
        {
            "conditionalFormatting" => !list.ChildElements.Any(static c => c.LocalNameString == "cfRule"),
            "conditionalFormattings" or "ext" or "extLst" => !list.ChildElements.Any(),
            _ => false,
        };

        private static void AddOnce(List<MarkupNode> list, MarkupNode node)
        {
            if (!node.IsNull && !list.Contains(node))
            {
                list.Add(node);
            }
        }

        private static MarkupNode Ancestor(MarkupNode e, string local)
        {
            MarkupNode n = e.Parent;
            while (!n.IsNull && n.Kind == MarkupNodeKind.Element && n.LocalNameString != local)
            {
                n = n.Parent;
            }

            return !n.IsNull && n.Kind == MarkupNodeKind.Element ? n : default;
        }

        private static string? Attr(MarkupNode e, string local) => RedactionSupport.Attr(e, local);

        private static bool IsChart(MarkupNode e)
        {
            string ns = Encoding.UTF8.GetString(e.NamespaceUriBytes);
            return ns.Contains("/chart", StringComparison.Ordinal);
        }

        private static bool IsNumber(string value) => double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out _);

        private void DropMarked(MarkupNode e, params string[] attributes)
        {
            foreach (string a in attributes)
            {
                if (Marked(e.GetAttribute(a)))
                {
                    e.RemoveAttribute(a);
                }
            }
        }

        // ECMA-376 Part 1 §21.2.2.150 and [MS-ODRAWXML] numDim: a point of a number cache holds a number. A point without one is
        // left out, which charts allow.
        private void ChartPoint(MarkupNode point, List<MarkupNode> remove)
        {
            MarkupNode list = point.Parent;
            if (!IsChart(point) || !(list.LocalNameString is "numCache" or "numLit" || list.LocalNameString == "lvl" && list.Parent.LocalNameString == "numDim"))
            {
                return;
            }

            MarkupNode v = point.ChildElements.FirstOrDefault(static c => c.LocalNameString == "v");
            string value = v.IsNull ? point.InnerText : v.InnerText;
            if (Marked(value) && !IsNumber(value))
            {
                remove.Add(point);
            }
        }

        // ECMA-376 Part 1 §18.10.1.58 and §18.10.1.23: a number or date of a pivot cache. In a record the value becomes missing; a
        // shared item is referred to by its position, so it stays as a string item of its own.
        private void CacheValue(MarkupNode e, string root, bool changed)
        {
            string? v = Attr(e, "v");
            if (root is not ("pivotCacheDefinition" or "pivotCacheRecords")
                || v is not null && !Marked(v) || v is null && !changed)
            {
                return;
            }

            string p = RedactionSupport.Prefix(e);
            if (e.Parent.LocalNameString is "sharedItems" or "groupItems")
            {
                string item = ctx.Mark("\0item" + (_items++).ToString(CultureInfo.InvariantCulture), identifier: true);
                e.ReplaceWithXml(Encoding.UTF8.GetBytes($"<{p}s v=\"{item}\"/>"));
            }
            else
            {
                e.ReplaceWithXml(Encoding.UTF8.GetBytes($"<{p}m/>"));
            }
        }

        // A shared workbook's change history keeps every earlier value; it goes whole when one of its entries cannot stay.
        private void RevisionLog(string headers)
        {
            foreach (IPackagePart part in package.Parts.ToArray())
            {
                IReadOnlyList<Relationship> own = package.GetRelationships(part.Name);
                var keep = own.Where(static r => !r.Type.EndsWith("/revisionHeaders", StringComparison.Ordinal) && !r.Type.EndsWith("/usernames", StringComparison.Ordinal)).ToList();
                if (keep.Count != own.Count)
                {
                    package.SetRelationships(part.Name, keep);
                }
            }

            foreach (Relationship r in package.GetRelationships(headers))
            {
                if (RedactionSupport.Resolve(package, headers, r) is { } log)
                {
                    package.RemovePart(log);
                }
            }

            package.RemovePart(headers);
            ctx.Report.Add("region-part", headers, 1);
        }

        // What has to agree between parts of a workbook.
        public void Workbook()
        {
            if (RedactionSupport.MainPart(package) is not { } main || RedactionSupport.Load(package, main, ctx.Limits) is not { } workbook
                || workbook.Root.IsNull || workbook.Root.LocalNameString != "workbook")
            {
                return;
            }

            SheetNames(main, workbook);
            UngroupablePivots(main);
            string[] strings = SharedStrings(main);
            foreach (IPackagePart part in package.Parts.ToArray())
            {
                if (part.ContentType.EndsWith("pivotCacheDefinition+xml", StringComparison.Ordinal))
                {
                    PivotCache(part.Name);
                    PivotHeaders(main, part.Name, strings);
                }
            }

            foreach (string sheet in RedactionSupport.RelatedParts(package, main, "/worksheet").ToList())
            {
                foreach (string table in RedactionSupport.RelatedParts(package, sheet, "/table").ToList())
                {
                    Table(sheet, table, strings);
                }
            }
        }

        private void SheetNames(string main, MarkupDocument workbook)
        {
            MarkupNode[] sheets = [.. RedactionSupport.Descendants(workbook.Root).Where(static e => e.LocalNameString == "sheet" && e.Parent.LocalNameString == "sheets")];
            var renames = new List<(string Old, string New)>();
            foreach (MarkupNode sheet in sheets)
            {
                if (Attr(sheet, "name") is { } name && name.Length > MaxSheetName && Marked(name))
                {
                    string shorter = ctx.Mark("\0sheet" + name, identifier: true);
                    sheet.SetAttribute("name", shorter);
                    renames.Add((name, shorter));
                }
            }

            if (renames.Count == 0)
            {
                return;
            }

            RedactionSupport.Save(package, main, workbook);
            foreach (IPackagePart part in package.Parts.ToArray())
            {
                if (!part.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || RedactionSupport.Load(package, part.Name, ctx.Limits) is not { } doc || doc.Root.IsNull)
                {
                    continue;
                }

                foreach (MarkupNode e in RedactionSupport.Descendants(doc.DocumentNode).ToArray())
                {
                    var edits = new List<(string Name, string Value)>();
                    foreach (MarkupAttributeRef a in e.Attributes)
                    {
                        if (!a.IsNamespaceDeclaration && Renamed(a.Value, renames, a.LocalName.SequenceEqual("sheet"u8)) is { } value)
                        {
                            edits.Add((Encoding.UTF8.GetString(a.RawName), value));
                        }
                    }

                    foreach ((string attribute, string value) in edits)
                    {
                        e.SetAttribute(attribute, value);
                    }

                    if (!e.ChildElements.Any() && Renamed(e.InnerText, renames, false) is { } text)
                    {
                        e.SetText(text);
                    }
                }

                RedactionSupport.Save(package, part.Name, doc);
            }
        }

        // The value with references to renamed sheets changed, or null when it has none.
        private static string? Renamed(string value, List<(string Old, string New)> renames, bool isName)
        {
            string result = value;
            foreach ((string old, string now) in renames)
            {
                if (isName && result == old)
                {
                    result = now;
                    continue;
                }

                result = result.Replace("'" + old.Replace("'", "''", StringComparison.Ordinal) + "'!", now + "!", StringComparison.OrdinalIgnoreCase)
                    .Replace(old + "!", now + "!", StringComparison.OrdinalIgnoreCase);
            }

            return result == value ? null : result;
        }

        // The type flags of a cache field say what its items and record values are (ECMA-376 Part 1 §18.10.1.90); calculated
        // fields name other fields.
        private void PivotCache(string definition)
        {
            if (RedactionSupport.Load(package, definition, ctx.Limits) is not { } doc || doc.Root.IsNull)
            {
                return;
            }

            MarkupNode[] fields = [.. RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "cacheField")];
            string? records = RedactionSupport.RelatedParts(package, definition, "/pivotCacheRecords").FirstOrDefault();
            MarkupDocument? values = records is null ? null : RedactionSupport.Load(package, records, ctx.Limits);
            if (!Changed(definition) && (records is null || !Changed(records)))
            {
                return;
            }

            MarkupNode[][] rows = values is null || values.Root.IsNull
                ? []
                : [.. values.Root.ChildElements.Where(static r => r.LocalNameString == "r").Select(static r => r.ChildElements.ToArray())];
            string[] names = [.. fields.Select(static f => Attr(f, "name") ?? string.Empty).Where(static n => n.Length > 0).OrderByDescending(static n => n.Length)];
            int column = 0;
            foreach (MarkupNode field in fields)
            {
                Formula(field, names);
                if (Attr(field, "databaseField") is "0" or "false")
                {
                    continue;
                }

                int at = column++;
                MarkupNode shared = field.ChildElements.FirstOrDefault(static c => c.LocalNameString == "sharedItems");
                if (shared.IsNull)
                {
                    continue;
                }

                List<MarkupNode> items = [.. shared.ChildElements];
                if (items.Count == 0)
                {
                    items = [.. rows.Where(r => at < r.Length).Select(r => r[at])];
                }

                Flags(shared, items);
            }

            string[] all = [.. names.Concat(RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "s").Select(static e => Attr(e, "v") ?? string.Empty)
                .Where(static n => n.Length > 0)).OrderByDescending(static n => n.Length)];
            foreach (MarkupNode item in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "calculatedItem"))
            {
                Formula(item, all);
            }

            RedactionSupport.Save(package, definition, doc);
        }

        // ECMA-376 Part 1 §18.10.1.75: a field grouped by ranges needs numbers or dates to group. Where they are gone, the pivot
        // table goes with its cache; its cells keep what they show.
        private void UngroupablePivots(string main)
        {
            string[] broken = [.. RedactionSupport.RelatedParts(package, main, "/pivotCacheDefinition").Where(Ungroupable)];
            if (broken.Length == 0 || RedactionSupport.Load(package, main, ctx.Limits) is not { } workbook)
            {
                return;
            }

            HashSet<string> before = RedactionSupport.Reachable(package);
            var tables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (IPackagePart part in package.Parts.ToArray())
            {
                foreach (string table in RedactionSupport.RelatedParts(package, part.Name, "/pivotTable").ToList())
                {
                    if (RedactionSupport.RelatedParts(package, table, "/pivotCacheDefinition").Any(broken.Contains))
                    {
                        if (RedactionSupport.Load(package, table, ctx.Limits) is { } doc && !doc.Root.IsNull && Attr(doc.Root, "name") is { } pivot)
                        {
                            tables.Add(pivot);
                        }

                        Unrelate(part.Name, table);
                    }
                }
            }

            foreach (MarkupNode entry in RedactionSupport.Descendants(workbook.Root).Where(static e => e.LocalNameString == "pivotCache").ToArray())
            {
                if (RedactionSupport.RelatedPart(package, main, Attr(entry, "id") ?? string.Empty) is { } definition && broken.Contains(definition))
                {
                    MarkupNode list = entry.Parent;
                    entry.Remove();
                    if (!list.ChildElements.Any())
                    {
                        list.Remove();
                    }
                }
            }

            RedactionSupport.Save(package, main, workbook);
            foreach (string definition in broken)
            {
                Unrelate(main, definition);
            }

            RemoveSlicers(main, tables);

            // A chart drawn from a removed pivot table keeps its cached series and stands on its own.
            foreach (IPackagePart part in package.Parts.ToArray())
            {
                if (part.ContentType.EndsWith("drawingml.chart+xml", StringComparison.Ordinal) && RedactionSupport.Load(package, part.Name, ctx.Limits) is { } chart && !chart.Root.IsNull)
                {
                    foreach (MarkupNode source in chart.Root.ChildElements.Where(static e => e.LocalNameString == "pivotSource").ToArray())
                    {
                        if (tables.Any(t => source.InnerText.Contains(t, StringComparison.OrdinalIgnoreCase)))
                        {
                            source.Remove();
                        }
                    }

                    RedactionSupport.Save(package, part.Name, chart);
                }
            }

            RedactionReport report = ctx.Report;
            RedactionSupport.RemoveNewlyUnreachable(package, before, report);
        }

        // [MS-XLSX] slicers and timelines of a removed pivot table go with it: their caches, their entries in the workbook and on
        // the sheets.
        private void RemoveSlicers(string main, HashSet<string> tables)
        {
            var gone = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string kind in (string[])["/slicerCache", "/timelineCacheDefinition"])
            {
                foreach (string cache in RedactionSupport.RelatedParts(package, main, kind).ToList())
                {
                    if (RedactionSupport.Load(package, cache, ctx.Limits) is { } doc && !doc.Root.IsNull
                        && RedactionSupport.Descendants(doc.Root).Any(e => e.LocalNameString == "pivotTable" && tables.Contains(Attr(e, "name") ?? string.Empty)))
                    {
                        gone.Add(Attr(doc.Root, "name") ?? string.Empty);
                        DropEntries(main, cache);
                    }
                }
            }

            if (gone.Count == 0)
            {
                return;
            }

            foreach (IPackagePart sheet in package.Parts.ToArray())
            {
                foreach (string part in RedactionSupport.RelatedParts(package, sheet.Name, "/slicer").Concat(RedactionSupport.RelatedParts(package, sheet.Name, "/timeline")).ToList())
                {
                    if (RedactionSupport.Load(package, part, ctx.Limits) is not { } doc || doc.Root.IsNull)
                    {
                        continue;
                    }

                    foreach (MarkupNode slicer in doc.Root.ChildElements.Where(e => gone.Contains(Attr(e, "cache") ?? string.Empty)).ToArray())
                    {
                        slicer.Remove();
                    }

                    if (doc.Root.ChildElements.Any())
                    {
                        RedactionSupport.Save(package, part, doc);
                    }
                    else
                    {
                        DropEntries(sheet.Name, part);
                    }
                }
            }
        }

        // Removes the relationship from a part to another, and the elements of the part that used it, with the lists left empty.
        private void DropEntries(string owner, string target)
        {
            string[] ids = [.. package.GetRelationships(owner).Where(r => RedactionSupport.Resolve(package, owner, r) == target).Select(static r => r.Id)];
            if (RedactionSupport.Load(package, owner, ctx.Limits) is { } doc && !doc.Root.IsNull)
            {
                foreach (MarkupNode entry in RedactionSupport.Descendants(doc.Root).Where(e => ids.Contains(Attr(e, "id"))).ToArray())
                {
                    MarkupNode parent = entry.Parent;
                    entry.Remove();
                    while (parent != doc.Root && !parent.ChildElements.Any())
                    {
                        MarkupNode above = parent.Parent;
                        parent.Remove();
                        parent = above;
                    }
                }

                RedactionSupport.Save(package, owner, doc);
            }

            Unrelate(owner, target);
        }

        private bool Ungroupable(string definition)
        {
            string? records = RedactionSupport.RelatedParts(package, definition, "/pivotCacheRecords").FirstOrDefault();
            if (!Changed(definition) && (records is null || !Changed(records))
                || RedactionSupport.Load(package, definition, ctx.Limits) is not { } doc || doc.Root.IsNull)
            {
                return false;
            }

            MarkupNode[] fields = [.. RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "cacheField")];
            for (int i = 0; i < fields.Length; i++)
            {
                MarkupNode range = RedactionSupport.Descendants(fields[i]).FirstOrDefault(static e => e.LocalNameString == "rangePr");
                if (range.IsNull)
                {
                    continue;
                }

                bool dates = Attr(range, "groupBy") is not (null or "range");
                int at = int.TryParse(Attr(range.Parent, "base"), NumberStyles.None, CultureInfo.InvariantCulture, out int b) && b < fields.Length ? b : i;
                MarkupNode[] items = [.. RedactionSupport.ChildrenNamed(fields[at], "sharedItems").SelectMany(static s => s.ChildElements)];
                if (_brokenGroups.Contains(definition)
                    || Attr(range, dates ? "startDate" : "startNum") is null || Attr(range, dates ? "endDate" : "endNum") is null
                    || items.Any(static v => v.LocalNameString is "s" or "m"))
                {
                    return true;
                }

                // A field without items keeps its values in the records.
                if (items.Length == 0 && records is not null && Changed(records) && RedactionSupport.Load(package, records, ctx.Limits) is { } values && !values.Root.IsNull
                    && values.Root.ChildElements.Any(r => r.ChildElements.ElementAtOrDefault(at) is { IsNull: false, LocalNameString: "m" }))
                {
                    return true;
                }
            }

            return false;
        }

        private void Unrelate(string owner, string target) =>
            package.SetRelationships(owner, [.. package.GetRelationships(owner).Where(r => RedactionSupport.Resolve(package, owner, r) != target)]);

        // The header cells of a pivot table's source say the field names, so that a refresh finds the fields again.
        private void PivotHeaders(string main, string definition, string[] strings)
        {
            if (RedactionSupport.Load(package, definition, ctx.Limits) is not { } doc || doc.Root.IsNull
                || RedactionSupport.Load(package, main, ctx.Limits) is not { } workbook || workbook.Root.IsNull
                || RedactionSupport.Descendants(doc.Root).FirstOrDefault(static e => e.LocalNameString == "worksheetSource") is not { IsNull: false } source
                || Attr(source, "sheet") is not { } sheetName || Attr(source, "ref") is not { } area || Position(area.Split(':')[0]) is not { } start)
            {
                return;
            }

            string[] names = [.. RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "cacheField" && Attr(e, "databaseField") is not ("0" or "false"))
                .Select(static f => Attr(f, "name") ?? string.Empty)];
            MarkupNode entry = RedactionSupport.Descendants(workbook.Root).FirstOrDefault(e => e.LocalNameString == "sheet" && Attr(e, "name") == sheetName);
            if (entry.IsNull || !names.Any(Marked) || RedactionSupport.RelatedPart(package, main, Attr(entry, "id") ?? string.Empty) is not { } sheetPart
                || RedactionSupport.Load(package, sheetPart, ctx.Limits) is not { } sheet || sheet.Root.IsNull)
            {
                return;
            }

            foreach ((int i, MarkupNode cell) in HeaderCells(sheet.Root, start, names.Length))
            {
                if (Marked(names[i]) && Shown(cell, strings) != EncodedText.DecodeX(names[i]))
                {
                    Write(cell, EncodedText.DecodeX(names[i]));
                }
            }

            RedactionSupport.Save(package, sheetPart, sheet);
        }

        private static Dictionary<int, MarkupNode> HeaderCells(MarkupNode sheet, (int Row, int Column) start, int width)
        {
            var cells = new Dictionary<int, MarkupNode>();
            foreach (MarkupNode c in RedactionSupport.Descendants(sheet).Where(static e => e.LocalNameString == "c"))
            {
                if (Attr(c, "r") is { } r && Position(r) is { } p && p.Row == start.Row && p.Column >= start.Column && p.Column < start.Column + width)
                {
                    cells[p.Column - start.Column] = c;
                }
            }

            return cells;
        }

        private void Formula(MarkupNode field, string[] names)
        {
            if (Attr(field, "formula") is not { } formula || !Marked(formula))
            {
                return;
            }

            string rest = names.Aggregate(formula, static (text, name) => text.Replace(name, " ", StringComparison.OrdinalIgnoreCase));
            if (Marked(rest))
            {
                field.SetAttribute("formula", "TRUE");
            }
        }

        private static void Flags(MarkupNode shared, List<MarkupNode> items)
        {
            if (items.Count == 0)
            {
                return;
            }

            bool text = items.Any(static i => i.LocalNameString is "s" or "b" or "e");
            bool number = items.Any(static i => i.LocalNameString == "n");
            bool date = items.Any(static i => i.LocalNameString == "d");
            bool blank = items.Any(static i => i.LocalNameString == "m");
            bool wasNumber = Attr(shared, "containsNumber") is "1" or "true";
            bool wasText = Attr(shared, "containsString") is not ("0" or "false");
            bool wasBlank = Attr(shared, "containsBlank") is "1" or "true";
            bool wasDate = Attr(shared, "containsDate") is "1" or "true";
            if (number == wasNumber && text == wasText && blank == wasBlank && date == wasDate)
            {
                return;
            }

            Set(shared, "containsSemiMixedTypes", text || blank, true);
            Set(shared, "containsNonDate", text || number, true);
            Set(shared, "containsDate", date, false);
            Set(shared, "containsString", text, true);
            Set(shared, "containsBlank", blank, false);
            Set(shared, "containsMixedTypes", (text ? 1 : 0) + (number ? 1 : 0) + (date ? 1 : 0) > 1, false);
            Set(shared, "containsNumber", number, false);
            if (!number)
            {
                shared.RemoveAttribute("containsInteger");
                shared.RemoveAttribute("minValue");
                shared.RemoveAttribute("maxValue");
            }

            if (!date)
            {
                shared.RemoveAttribute("minDate");
                shared.RemoveAttribute("maxDate");
            }
        }

        private static void Set(MarkupNode e, string attribute, bool value, bool byDefault)
        {
            if (value == byDefault)
            {
                e.RemoveAttribute(attribute);
            }
            else
            {
                e.SetAttribute(attribute, value ? "1" : "0");
            }
        }

        private string[] SharedStrings(string main)
        {
            string? part = RedactionSupport.RelatedParts(package, main, "/sharedStrings").FirstOrDefault();
            if (part is null || RedactionSupport.Load(package, part, ctx.Limits) is not { } doc || doc.Root.IsNull)
            {
                return [];
            }

            return [.. doc.Root.ChildElements.Where(static e => e.LocalNameString == "si").Select(static si => string.Concat(
                RedactionSupport.Descendants(si).Where(static t => t.LocalNameString == "t" && t.Parent.LocalNameString != "rPh").Select(static t => t.InnerText)))];
        }

        // ECMA-376 Part 1 §18.5.1.3: a table's column names differ from each other and are what its header cells say.
        private void Table(string sheetPart, string tablePart, string[] strings)
        {
            if (RedactionSupport.Load(package, tablePart, ctx.Limits) is not { } table || table.Root.IsNull
                || RedactionSupport.Load(package, sheetPart, ctx.Limits) is not { } sheet || sheet.Root.IsNull
                || Attr(table.Root, "headerRowCount") == "0"
                || Attr(table.Root, "ref") is not { } area || Position(area.Split(':')[0]) is not { } start)
            {
                return;
            }

            MarkupNode[] columns = [.. RedactionSupport.Descendants(table.Root).Where(static e => e.LocalNameString == "tableColumn")];
            Dictionary<int, MarkupNode> cells = HeaderCells(sheet.Root, start, columns.Length);
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < columns.Length; i++)
            {
                string name = EncodedText.DecodeX(Attr(columns[i], "name") ?? string.Empty);
                string? shown = cells.TryGetValue(i, out MarkupNode cell) ? Shown(cell, strings) : null;
                if (Marked(name))
                {
                    string unique = name;
                    while (used.Contains(unique))
                    {
                        unique += _mark;
                        ctx.Marks.Add(unique);
                    }

                    if (unique != name)
                    {
                        name = unique;
                        columns[i].SetAttribute("name", EncodedText.EncodeX(name));
                    }

                    if (shown is not null && shown != name)
                    {
                        Write(cell, name);
                    }
                }

                used.Add(name);
            }

            RedactionSupport.Save(package, tablePart, table);
            RedactionSupport.Save(package, sheetPart, sheet);
        }

        private static string Shown(MarkupNode cell, string[] strings)
        {
            if (Attr(cell, "t") == "s")
            {
                MarkupNode v = cell.ChildElements.FirstOrDefault(static c => c.LocalNameString == "v");
                return !v.IsNull && int.TryParse(v.InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int i) && i >= 0 && i < strings.Length
                    ? EncodedText.DecodeX(strings[i])
                    : string.Empty;
            }

            return EncodedText.DecodeX(string.Concat(RedactionSupport.Descendants(cell).Where(static e => e.LocalNameString is "t" or "v").Select(static e => e.InnerText)));
        }

        private static void Write(MarkupNode cell, string text)
        {
            foreach (MarkupNode child in cell.ChildElements.Where(static c => c.LocalNameString is "f" or "v" or "is").ToArray())
            {
                child.Remove();
            }

            string p = RedactionSupport.Prefix(cell);
            cell.SetAttribute("t", "inlineStr");
            cell.AppendXml(Encoding.UTF8.GetBytes($"<{p}is><{p}t xml:space=\"preserve\">{SecurityElement.Escape(EncodedText.EncodeX(text))}</{p}t></{p}is>"));
        }

        private static (int Row, int Column)? Position(string reference)
        {
            int i = 0;
            int column = 0;
            while (i < reference.Length && (char.IsAsciiLetterUpper(reference[i]) || reference[i] == '$'))
            {
                column = reference[i] == '$' ? column : column * 26 + reference[i] - 'A' + 1;
                i++;
            }

            return int.TryParse(reference.AsSpan(i).TrimStart('$'), NumberStyles.None, CultureInfo.InvariantCulture, out int row) && column > 0 ? (row, column) : null;
        }
    }
}
