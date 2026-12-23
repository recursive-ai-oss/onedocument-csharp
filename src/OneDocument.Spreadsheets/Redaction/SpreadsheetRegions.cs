using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Spreadsheets;

// Cell-range regions of a workbook: the cells are emptied (styles stay), and what the file stores because of their content goes with them:
// strings, comments, links, rules, filter values, table column names, results of formulas that read them, chart and link caches.
internal static partial class SpreadsheetRegions
{
    // Passes over the formulas before every remaining result is taken as derived from the region.
    private const int MaxDependencyPasses = 32;

    private sealed class RegionState(string asked, CellRangeRegion area)
    {
        public string Asked { get; } = asked;

        public CellRangeRegion Area { get; set; } = area;

        public int Removed { get; set; }
    }

    private sealed record PlacedCell(MarkupNode Node, int Row, int Column);

    private sealed class SheetState(int index, string name, string part, MarkupDocument doc)
    {
        public int Index { get; } = index;

        public string Name { get; } = name;

        public string Part { get; } = part;

        public MarkupDocument Doc { get; } = doc;

        public List<PlacedCell> Cells { get; } = [];

        public Dictionary<(int Row, int Column), MarkupNode> At { get; } = [];

        public List<TableState> Tables { get; } = [];

        public List<RegionState> Regions { get; } = [];

        public bool In(int row, int column) => Regions.Exists(r => r.Area.Contains(row, column));
    }

    private sealed class TableState(string part, MarkupDocument doc, RegionTable table)
    {
        public string Part { get; } = part;

        public MarkupDocument Doc { get; } = doc;

        public RegionTable Table { get; } = table;
    }

    private sealed class Operation(OpcPackage package, RedactionReport report, OfficeLimits limits, string workbookPart, MarkupDocument workbook)
    {
        public OpcPackage Package { get; } = package;

        public RedactionReport Report { get; } = report;

        public OfficeLimits Limits { get; } = limits;

        public string WorkbookPart { get; } = workbookPart;

        public MarkupDocument Workbook { get; } = workbook;

        public RegionReferences References { get; } = new(limits);

        public List<SheetState> Sheets { get; } = [];

        public HashSet<int> ClearedStrings { get; } = [];

        public List<ExternalArea> External { get; } = [];

        public bool FormulasRemoved { get; set; }

        public bool ResultsDropped { get; set; }

        public bool RichValues { get; set; }
    }

    public static void Apply(OpcPackage package, RedactionPlan plan, RedactionReport report, OfficeLimits limits)
    {
        Nesting.Check();
        var ranges = new List<CellRangeRegion>();
        foreach (RedactionRegion region in plan.Regions)
        {
            if (region is CellRangeRegion r)
            {
                ranges.Add(r);
            }
            else
            {
                report.Gap("redaction.region-not-applicable", region.GetType().Name, "Only cell-range regions apply to a workbook.");
            }
        }

        if (ranges.Count == 0)
        {
            return;
        }

        string? workbookPart = RedactionSupport.MainPart(package);
        MarkupDocument? workbook = workbookPart is null ? null : RedactionSupport.Load(package, workbookPart, limits);
        if (workbookPart is null || workbook is null || workbook.Root.IsNull)
        {
            report.Gap("redaction.region-failed", "/", "The workbook part could not be read.");
            return;
        }

        HashSet<string> before = RedactionSupport.Reachable(package);
        var op = new Operation(package, report, limits, workbookPart, workbook);
        Load(op, ranges);
        foreach (CellRangeRegion r in ranges)
        {
            if (!op.Sheets.Exists(s => string.Equals(s.Name, r.Sheet, StringComparison.OrdinalIgnoreCase)))
            {
                report.Gap("redaction.region-failed", r.Sheet + "!" + r.Range, "No sheet with cells has this name.");
            }
        }

        List<SheetState> targets = op.Sheets.Where(static s => s.Regions.Count > 0).ToList();
        if (targets.Count == 0)
        {
            return;
        }

        foreach (SheetState sheet in targets)
        {
            ExpandOverMerges(sheet);
            foreach (RegionState r in sheet.Regions)
            {
                op.References.AddRegion(sheet.Index, r.Area);
            }
        }

        foreach (SheetState sheet in targets)
        {
            DetachSharedFormulas(sheet, limits);
            CheckArrays(op, sheet);
        }

        foreach (SheetState sheet in targets)
        {
            EmptyCells(op, sheet);
        }

        RenameColumns(op, targets);
        foreach (SheetState sheet in targets)
        {
            TableFormulas(op, sheet);
        }

        DropDerivedResults(op);
        foreach (SheetState sheet in op.Sheets)
        {
            Filters(op, sheet);
        }

        foreach (SheetState sheet in targets)
        {
            Rules(op, sheet);
            Annotations(op, sheet);
        }

        foreach (SheetState sheet in op.Sheets)
        {
            RedactionSupport.Save(package, sheet.Part, sheet.Doc);
            foreach (TableState table in sheet.Tables)
            {
                RedactionSupport.Save(package, table.Part, table.Doc);
            }
        }

        foreach (SheetState sheet in targets)
        {
            // Hyperlinks removed above leave their external targets in the sheet's relationships until they are dropped.
            if (RedactionSupport.Load(package, sheet.Part, limits) is { } after)
            {
                RedactionSupport.DropUnusedRelationships(package, sheet.Part, after, package.GetRelationships(sheet.Part).Where(static r => r.TargetMode == RelationshipTargetMode.External).Select(static r => r.Id));
            }
        }

        if (op.ClearedStrings.Count > 0)
        {
            BlankSharedStrings(package, workbookPart, op.ClearedStrings, report, limits);
        }

        if (op.FormulasRemoved)
        {
            DropCalcChain(package, workbookPart);
        }

        Charts(op);
        LinkedText(op);
        CameraPictures(op);
        Pivots(op);
        ExternalCaches(op);
        StoredElsewhere(op);
        Workbook(op);
        _ = RedactionSupport.RemoveNewlyUnreachable(package, before, report);

        foreach (SheetState sheet in targets)
        {
            foreach (RegionState r in sheet.Regions)
            {
                string where = sheet.Name + "!" + Address(r.Area.FirstRow, r.Area.FirstColumn) + ":" + Address(r.Area.LastRow, r.Area.LastColumn);
                if (r.Removed == 0)
                {
                    report.Gap("redaction.region-failed", sheet.Name + "!" + r.Asked, "The region holds nothing, so nothing was removed.");
                }
                else
                {
                    report.Add("region", sheet.Part + "!" + where, r.Removed);
                }
            }
        }
    }

    private static string Address(int row, int column) => new CellAddress(row, column).ToString();

    private static string? RelId(MarkupNode e) =>
        e.GetAttribute("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id")
        ?? e.GetAttribute("http://purl.oclc.org/ooxml/officeDocument/relationships", "id");

    private static void Load(Operation op, List<CellRangeRegion> ranges)
    {
        Nesting.Check();
        int index = 0;
        foreach (MarkupNode sheet in RedactionSupport.Descendants(op.Workbook.Root).Where(static e => RedactionSupport.Is(e, NsKind.Sml, "sheet")))
        {
            string name = sheet.GetAttribute("name") ?? string.Empty;
            op.References.Sheets.Add(name);
            int i = index++;
            string? part = RelId(sheet) is { } rid ? RedactionSupport.RelatedPart(op.Package, op.WorkbookPart, rid) : null;
            MarkupDocument? doc = part is null ? null : RedactionSupport.Load(op.Package, part, op.Limits);
            if (part is null || doc is null || doc.Root.IsNull)
            {
                op.Report.Unchecked("redaction.region-failed", part ?? name, "A sheet could not be read, so what it stores about the region is not known.");
                continue;
            }

            // A chart sheet has no cells.
            if (!RedactionSupport.ChildrenNamed(doc.Root, "sheetData").Any())
            {
                continue;
            }

            var state = new SheetState(i, name, part, doc);
            Place(op, state);
            foreach (CellRangeRegion r in ranges.Where(r => string.Equals(r.Sheet, name, StringComparison.OrdinalIgnoreCase)))
            {
                state.Regions.Add(new RegionState(r.Range, r));
            }

            LoadTables(op, state);
            op.Sheets.Add(state);
        }

        foreach (MarkupNode defined in RedactionSupport.Descendants(op.Workbook.Root).Where(static e => RedactionSupport.Is(e, NsKind.Sml, "definedName")))
        {
            if (defined.GetAttribute("name") is { } name)
            {
                int scope = int.TryParse(defined.GetAttribute("localSheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out int local) ? local : -1;
                op.References.Names[(scope, name.ToUpperInvariant())] = defined.InnerText;
            }
        }
    }

    // ECMA-376 Part 1: the r attribute of a cell and of a row is optional; without it a cell follows the one before
    // it, and a row the row before it.
    private static void Place(Operation op, SheetState sheet)
    {
        int row = 0;
        bool bad = false;
        foreach (MarkupNode data in RedactionSupport.ChildrenNamed(sheet.Doc.Root, "sheetData"))
        {
            foreach (MarkupNode r in RedactionSupport.ChildrenNamed(data, "row"))
            {
                string? number = r.GetAttribute("r");
                if (number is null)
                {
                    row++;
                }
                else if (!int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out row))
                {
                    bad = true;
                }

                int column = 0;
                foreach (MarkupNode c in RedactionSupport.ChildrenNamed(r, "c"))
                {
                    int at = row;
                    if (c.GetAttribute("r") is not { } address)
                    {
                        column++;
                    }
                    else if (!CellRangeRegion.TryParseCell(address, out at, out column))
                    {
                        bad = true;
                        continue;
                    }

                    var cell = new PlacedCell(c, at, column);
                    sheet.Cells.Add(cell);
                    bad |= !sheet.At.TryAdd((at, column), c);
                }
            }
        }

        if (bad || RedactionSupport.Descendants(sheet.Doc.Root).Count(static e => RedactionSupport.Is(e, NsKind.Sml, "c")) != sheet.Cells.Count)
        {
            op.Report.Unchecked("redaction.region-failed", sheet.Part, "Some cells of this sheet cannot be given an address of their own, so the region cannot be resolved to exact cells.");
        }
    }

    private static void LoadTables(Operation op, SheetState sheet)
    {
        foreach (string part in RedactionSupport.RelatedParts(op.Package, sheet.Part, "/table").ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(op.Package, part, op.Limits);
            if (doc is null || doc.Root.IsNull || doc.Root.GetAttribute("ref") is not { } reference || !CellRangeRegion.TryParse(reference, out int r1, out int c1, out int r2, out int c2))
            {
                op.Report.Unchecked("redaction.region-failed", part, "A table could not be read.");
                continue;
            }

            string name = doc.Root.GetAttribute("displayName") ?? doc.Root.GetAttribute("name") ?? string.Empty;
            var table = new RegionTable(name, sheet.Index, r1, c1, r2, c2,
                Number(doc.Root.GetAttribute("headerRowCount"), 1), Number(doc.Root.GetAttribute("totalsRowCount"), 0),
                Columns(doc).Select(static c => c.GetAttribute("name") ?? string.Empty).ToList());
            sheet.Tables.Add(new TableState(part, doc, table));
            op.References.Tables[name] = table;
        }

        static int Number(string? s, int fallback) => int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out int n) ? n : fallback;
    }

    private static List<MarkupNode> Columns(MarkupDocument table) =>
        RedactionSupport.ChildrenNamed(table.Root, "tableColumns").SelectMany(static t => RedactionSupport.ChildrenNamed(t, "tableColumn")).ToList();

    // A merged cell is one cell: a region that takes part of it takes all of it.
    private static void ExpandOverMerges(SheetState sheet)
    {
        var merges = new List<(int R1, int C1, int R2, int C2)>();
        foreach (MarkupNode m in RedactionSupport.Descendants(sheet.Doc.Root).Where(static e => RedactionSupport.Is(e, NsKind.Sml, "mergeCell")))
        {
            if (m.GetAttribute("ref") is { } reference && CellRangeRegion.TryParse(reference, out int r1, out int c1, out int r2, out int c2))
            {
                merges.Add((r1, c1, r2, c2));
            }
        }

        foreach (RegionState r in sheet.Regions)
        {
            (int r1, int c1, int r2, int c2) = (r.Area.FirstRow, r.Area.FirstColumn, r.Area.LastRow, r.Area.LastColumn);
            bool grew = false;
            foreach ((int m1, int n1, int m2, int n2) in merges)
            {
                if (m1 <= r2 && m2 >= r1 && n1 <= c2 && n2 >= c1 && (m1 < r1 || m2 > r2 || n1 < c1 || n2 > c2))
                {
                    (r1, c1, r2, c2) = (Math.Min(r1, m1), Math.Min(c1, n1), Math.Max(r2, m2), Math.Max(c2, n2));
                    grew = true;
                }
            }

            if (grew)
            {
                r.Area = new CellRangeRegion(sheet.Name, Address(r1, c1) + ":" + Address(r2, c2));
            }
        }
    }

    // ECMA-376 Part 1 §18.3.1.40: only the master of a shared formula carries its text. Before a master inside the region is emptied,
    // the cells of its group outside the region get their own formulas.
    private static void DetachSharedFormulas(SheetState sheet, OfficeLimits limits)
    {
        var masters = new Dictionary<string, (int Row, int Column, string Text)>(StringComparer.Ordinal);
        var dependents = new List<(MarkupNode F, int Row, int Column, string Index)>();
        foreach ((MarkupNode c, int row, int col) in sheet.Cells)
        {
            foreach (MarkupNode f in RedactionSupport.ChildrenNamed(c, "f"))
            {
                if (f.GetAttribute("t") != "shared" || f.GetAttribute("si") is not { } index)
                {
                    continue;
                }

                if (f.InnerText is { Length: > 0 } text)
                {
                    masters[index] = (row, col, text);
                }
                else
                {
                    dependents.Add((f, row, col, index));
                }
            }
        }

        foreach ((MarkupNode f, int row, int col, string index) in dependents)
        {
            if (sheet.In(row, col) || !masters.TryGetValue(index, out var m) || !sheet.In(m.Row, m.Column))
            {
                continue;
            }

            // A formula that cannot be parsed cannot be moved; the cell then keeps its last value only.
            string? text = CellStore.TranslateFormula(m.Text, row - m.Row, col - m.Column, limits);
            if (text is null)
            {
                f.Remove();
                continue;
            }

            f.RemoveAttribute("t");
            f.RemoveAttribute("si");
            f.SetText(text);
        }
    }

    // An array formula or data table that the region cuts through cannot be taken apart: it keeps values outside, or it rebuilds those inside.
    private static void CheckArrays(Operation op, SheetState sheet)
    {
        foreach ((MarkupNode c, int row, int col) in sheet.Cells)
        {
            foreach (MarkupNode f in RedactionSupport.ChildrenNamed(c, "f"))
            {
                if (f.GetAttribute("t") == "shared" || f.GetAttribute("ref") is not { } extent || !CellRangeRegion.TryParse(extent, out int r1, out int c1, out int r2, out int c2)
                    || !sheet.Regions.Exists(r => r.Area.Intersects(r1, c1, r2, c2)) || (sheet.In(r1, c1) && sheet.In(r2, c2)))
                {
                    continue;
                }

                bool rebuilt = !sheet.In(row, col);
                bool kept = sheet.Cells.Any(o => o.Row >= r1 && o.Row <= r2 && o.Column >= c1 && o.Column <= c2 && !sheet.In(o.Row, o.Column) && HasValue(o.Node));
                if (rebuilt || kept)
                {
                    op.Report.Gap("redaction.shared-formula-extent", sheet.Part + "!" + Address(row, col), rebuilt
                        ? "An array formula or data table outside the region writes into it and would bring the values back."
                        : "An emptied cell holds an array formula or data table that extends outside the region; the cells outside keep their last values.");
                }
            }
        }
    }

    private static bool HasValue(MarkupNode cell) => RedactionSupport.ChildrenNamed(cell, "v").Any() || RedactionSupport.ChildrenNamed(cell, "is").Any();

    private static void CollectSharedString(MarkupNode cell, HashSet<int> into)
    {
        if (cell.GetAttribute("t") != "s")
        {
            return;
        }

        foreach (MarkupNode v in RedactionSupport.ChildrenNamed(cell, "v"))
        {
            if (int.TryParse(v.InnerText, out int index))
            {
                into.Add(index);
            }
        }
    }

    private static void EmptyCells(Operation op, SheetState sheet)
    {
        foreach ((MarkupNode c, int row, int col) in sheet.Cells)
        {
            if (!sheet.In(row, col))
            {
                continue;
            }

            bool content = c.ChildElements.Any();
            CollectSharedString(c, op.ClearedStrings);
            foreach (MarkupNode f in RedactionSupport.ChildrenNamed(c, "f"))
            {
                op.FormulasRemoved = true;

                // The values this formula fetched from another workbook are stored in this one.
                string text = f.InnerText;
                if (text.Contains('[', StringComparison.Ordinal))
                {
                    op.References.TryResolve(text, sheet.Index, [], row, external: op.External);
                }
            }

            foreach (MarkupNode child in c.ChildElements.ToList())
            {
                child.Remove();
            }

            // [MS-XLSX]: vm points at a rich value (a linked data type, a picture in a cell), which holds text of its own.
            op.RichValues |= c.GetAttribute("vm") is not null;
            c.RemoveAttribute("t");
            c.RemoveAttribute("cm");
            c.RemoveAttribute("vm");
            if (content)
            {
                Count(sheet, row, col);
            }
        }
    }

    private static void Count(SheetState sheet, int row, int column)
    {
        foreach (RegionState r in sheet.Regions.Where(r => r.Area.Contains(row, column)))
        {
            r.Removed++;
        }
    }

    private static bool Count(SheetState sheet, string sqref)
    {
        bool any = false;
        foreach (string piece in sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (CellRangeRegion.TryParse(piece, out int r1, out int c1, out int r2, out int c2))
            {
                foreach (RegionState r in sheet.Regions.Where(r => r.Area.Intersects(r1, c1, r2, c2)))
                {
                    r.Removed++;
                    any = true;
                }
            }
        }

        return any;
    }

    // ECMA-376 Part 1: a header cell and the name of its column are the same text, and formulas refer to the column by it.
    private static void RenameColumns(Operation op, List<SheetState> targets)
    {
        var renames = new List<(string Table, string Old, string New, SheetArea Area)>();
        foreach (SheetState sheet in targets)
        {
            foreach (TableState t in sheet.Tables)
            {
                RegionTable table = t.Table;
                if (table.HeaderRows == 0)
                {
                    continue;
                }

                List<MarkupNode> columns = Columns(t.Doc);
                int next = 1;
                for (int i = 0; i < columns.Count; i++)
                {
                    int col = table.Column1 + i;
                    if (!sheet.In(table.Row1, col))
                    {
                        continue;
                    }

                    string name;
                    do
                    {
                        name = "Redacted" + (next++).ToString(CultureInfo.InvariantCulture);
                    }
                    while (table.Columns.Contains(name, StringComparer.OrdinalIgnoreCase));

                    string old = table.Columns[i];
                    columns[i].SetAttribute("name", name);
                    columns[i].RemoveAttribute("uniqueName");
                    table.Columns[i] = name;
                    renames.Add((table.Name, old, name, new SheetArea(table.Sheet, table.Row1, table.Column1, table.Row2, table.Column2)));
                    if (sheet.At.TryGetValue((table.Row1, col), out MarkupNode cell))
                    {
                        string p = RedactionSupport.Prefix(cell);
                        cell.SetAttribute("t", "inlineStr");
                        cell.AppendXml(Encoding.UTF8.GetBytes($"<{p}is><{p}t>{name}</{p}t></{p}is>"));
                    }
                    else
                    {
                        op.Report.Unchecked("redaction.region-failed", t.Part, "A table header cell is missing, so the table could not be given a new column name safely.");
                    }

                    op.Report.Add("region-table-column", t.Part, 1);
                    RenameElsewhere(op, table.Name, old, name);
                }
            }
        }

        if (renames.Count == 0)
        {
            return;
        }

        string Apply(string formula, int sheet, int row, int column)
        {
            Nesting.Check();
            foreach ((string table, string old, string name, SheetArea a) in renames)
            {
                bool inside = a.Sheet == sheet && row >= a.Row1 && row <= a.Row2 && column >= a.Column1 && column <= a.Column2;
                if (inside || formula.Contains(table + "[", StringComparison.OrdinalIgnoreCase))
                {
                    string escaped = EscapeColumn(old);
                    formula = formula.Replace("[" + escaped + "]", "[" + name + "]", StringComparison.OrdinalIgnoreCase)
                        .Replace("[@" + escaped + "]", "[@" + name + "]", StringComparison.OrdinalIgnoreCase);
                }
            }

            return formula;
        }

        void Rewrite(MarkupNode node, int sheet, int row, int column)
        {
            string text = node.InnerText;
            string renamed = Apply(text, sheet, row, column);
            if (renamed != text)
            {
                node.SetText(renamed);
            }
        }

        foreach (SheetState sheet in op.Sheets)
        {
            foreach ((MarkupNode c, int row, int col) in sheet.Cells)
            {
                foreach (MarkupNode f in RedactionSupport.ChildrenNamed(c, "f"))
                {
                    Rewrite(f, sheet.Index, row, col);
                }
            }

            foreach (MarkupNode f in RedactionSupport.Descendants(sheet.Doc.Root).Where(static e => e.LocalNameString is "formula" or "formula1" or "formula2" || (e.LocalNameString == "f" && e.Parent.LocalNameString != "c")).ToList())
            {
                Rewrite(f, -1, 0, 0);
            }

            foreach (TableState t in sheet.Tables)
            {
                foreach (MarkupNode f in RedactionSupport.Descendants(t.Doc.Root).Where(static e => e.LocalNameString is "calculatedColumnFormula" or "totalsRowFormula").ToList())
                {
                    Rewrite(f, sheet.Index, t.Table.Row1, t.Table.Column1);
                }
            }
        }

        foreach (MarkupNode defined in RedactionSupport.Descendants(op.Workbook.Root).Where(static e => RedactionSupport.Is(e, NsKind.Sml, "definedName")).ToList())
        {
            Rewrite(defined, -1, 0, 0);
        }

        foreach ((int Sheet, string Name) key in op.References.Names.Keys.ToList())
        {
            op.References.Names[key] = Apply(op.References.Names[key], -1, 0, 0);
        }
    }

    private static string EscapeColumn(string name)
    {
        var sb = new StringBuilder(name.Length);
        foreach (char c in name)
        {
            if (c is '[' or ']' or '#' or '\'')
            {
                sb.Append('\'');
            }

            sb.Append(c);
        }

        return sb.ToString();
    }

    // Query tables and table slicers name the column too.
    private static void RenameElsewhere(Operation op, string table, string old, string name)
    {
        foreach (IPackagePart part in op.Package.Parts.ToArray())
        {
            bool query = part.ContentType.Contains("queryTable+xml", StringComparison.Ordinal);
            bool slicer = part.Name.Contains("/slicer", StringComparison.OrdinalIgnoreCase);
            if ((!query && !slicer) || RedactionSupport.Load(op.Package, part.Name, op.Limits) is not { } doc || doc.Root.IsNull)
            {
                continue;
            }

            foreach (MarkupNode e in RedactionSupport.Descendants(doc.Root).Prepend(doc.Root).ToList())
            {
                foreach (string attribute in (string[])(query ? ["name"] : ["caption", "sourceName"]))
                {
                    bool applies = query ? e.LocalNameString == "queryTableField" : e.LocalNameString is "slicer" or "slicerCacheDefinition";
                    if (applies && string.Equals(e.GetAttribute(attribute), old, StringComparison.OrdinalIgnoreCase))
                    {
                        e.SetAttribute(attribute, name);
                    }
                }
            }

            RedactionSupport.Save(op.Package, part.Name, doc);
        }
    }

    // A table keeps copies of its columns' formulas and the label of its totals row.
    private static void TableFormulas(Operation op, SheetState sheet)
    {
        foreach (TableState t in sheet.Tables)
        {
            RegionTable table = t.Table;
            int firstData = table.Row1 + table.HeaderRows;
            int lastData = table.Row2 - table.TotalsRows;
            List<MarkupNode> columns = Columns(t.Doc);
            for (int i = 0; i < columns.Count; i++)
            {
                int col = table.Column1 + i;
                if (sheet.Regions.Exists(r => r.Area.Intersects(firstData, col, Math.Max(firstData, lastData), col)))
                {
                    foreach (MarkupNode f in RedactionSupport.ChildrenNamed(columns[i], "calculatedColumnFormula").ToList())
                    {
                        f.Remove();
                        op.Report.Add("region-table-column", t.Part, 1);
                    }
                }

                if (table.TotalsRows > 0 && sheet.In(table.Row2, col))
                {
                    foreach (MarkupNode f in RedactionSupport.ChildrenNamed(columns[i], "totalsRowFormula").ToList())
                    {
                        f.Remove();
                    }

                    columns[i].RemoveAttribute("totalsRowFunction");
                    columns[i].RemoveAttribute("totalsRowLabel");
                }
            }
        }
    }

    private sealed class Formula(SheetState sheet, SheetArea cells, List<SheetArea> reads, bool unknown)
    {
        public SheetState Sheet { get; } = sheet;

        public SheetArea Cells { get; } = cells;

        public List<SheetArea> Reads { get; } = reads;

        public bool Unknown { get; } = unknown;
    }

    // A formula that reads a removed cell has its stored result, which is the removed content or follows from it. The result is dropped,
    // and so on through the formulas that read that one; the workbook is marked to be calculated when it is opened.
    private static void DropDerivedResults(Operation op)
    {
        var pending = new List<Formula>();
        foreach (SheetState sheet in op.Sheets)
        {
            var masters = new Dictionary<string, (int Row, int Column, string Text)>(StringComparer.Ordinal);
            foreach ((MarkupNode c, int row, int col) in sheet.Cells)
            {
                foreach (MarkupNode f in RedactionSupport.ChildrenNamed(c, "f"))
                {
                    string text = f.InnerText;
                    int rowOffset = 0;
                    int columnOffset = 0;
                    if (f.GetAttribute("t") == "shared" && f.GetAttribute("si") is { } index)
                    {
                        if (text.Length > 0)
                        {
                            masters[index] = (row, col, text);
                        }
                        else if (masters.TryGetValue(index, out var m))
                        {
                            (text, rowOffset, columnOffset) = (m.Text, row - m.Row, col - m.Column);
                        }
                    }

                    var cells = new SheetArea(sheet.Index, row, col, row, col);
                    if (f.GetAttribute("t") != "shared" && f.GetAttribute("ref") is { } extent && CellRangeRegion.TryParse(extent, out int r1, out int c1, out int r2, out int c2))
                    {
                        cells = new SheetArea(sheet.Index, r1, c1, r2, c2);
                    }

                    var reads = new List<SheetArea>();
                    bool unknown = false;
                    if (f.GetAttribute("t") == "dataTable")
                    {
                        // ECMA-376 Part 1: a data table reads its input cells and the row and column around it.
                        reads.Add(new SheetArea(sheet.Index, Math.Max(1, cells.Row1 - 1), Math.Max(1, cells.Column1 - 1), cells.Row2, cells.Column2));
                        foreach (string? input in (string?[])[f.GetAttribute("r1"), f.GetAttribute("r2")])
                        {
                            unknown |= input is not null && !op.References.TryResolve(input, sheet.Index, reads);
                        }
                    }
                    else
                    {
                        RegionTable? inside = sheet.Tables.Find(t => row >= t.Table.Row1 && row <= t.Table.Row2 && col >= t.Table.Column1 && col <= t.Table.Column2)?.Table;
                        unknown = !op.References.TryResolve(text, sheet.Index, reads, row, rowOffset, columnOffset, inside);
                    }

                    pending.Add(new Formula(sheet, cells, reads, unknown));
                }
            }
        }

        var drop = new List<Formula>();
        for (int pass = 0; pending.Count > 0; pass++)
        {
            bool changed = false;
            var rest = new List<Formula>(pending.Count);
            foreach (Formula f in pending)
            {
                if (pass >= MaxDependencyPasses || f.Unknown || f.Reads.Exists(op.References.Dirty))
                {
                    drop.Add(f);
                    changed = true;
                    foreach ((MarkupNode _, int row, int col) in Within(f.Sheet, f.Cells))
                    {
                        op.References.AddDependent(f.Cells.Sheet, row, col);
                    }
                }
                else
                {
                    rest.Add(f);
                }
            }

            pending = rest;
            if (!changed)
            {
                break;
            }
        }

        foreach (Formula f in drop)
        {
            int n = 0;
            foreach ((MarkupNode c, int row, int col) in Within(f.Sheet, f.Cells))
            {
                if (f.Sheet.In(row, col) || !HasValue(c))
                {
                    continue;
                }

                CollectSharedString(c, op.ClearedStrings);
                foreach (MarkupNode v in c.ChildElements.Where(static e => e.LocalNameString is "v" or "is").ToList())
                {
                    v.Remove();
                }

                c.RemoveAttribute("t");
                c.RemoveAttribute("vm");
                n++;
            }

            op.ResultsDropped |= n > 0;
            op.Report.Add("region-formula-result", f.Sheet.Part, n);
        }
    }

    private static IEnumerable<PlacedCell> Within(SheetState sheet, SheetArea a)
    {
        long size = (long)(a.Row2 - a.Row1 + 1) * (a.Column2 - a.Column1 + 1);
        if (size <= sheet.Cells.Count)
        {
            for (int r = a.Row1; r <= a.Row2; r++)
            {
                for (int c = a.Column1; c <= a.Column2; c++)
                {
                    if (sheet.At.TryGetValue((r, c), out MarkupNode node))
                    {
                        yield return new PlacedCell(node, r, c);
                    }
                }
            }

            yield break;
        }

        foreach (PlacedCell cell in sheet.Cells)
        {
            if (cell.Row >= a.Row1 && cell.Row <= a.Row2 && cell.Column >= a.Column1 && cell.Column <= a.Column2)
            {
                yield return cell;
            }
        }
    }

    // Filter criteria and custom sort lists are written from the values of the column they apply to.
    private static void Filters(Operation op, SheetState sheet)
    {
        foreach ((MarkupDocument doc, string part) in sheet.Tables.Select(static t => (t.Doc, t.Part)).Prepend((sheet.Doc, sheet.Part)))
        {
            foreach (MarkupNode filter in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "autoFilter").ToList())
            {
                if (filter.GetAttribute("ref") is not { } reference || !CellRangeRegion.TryParse(reference, out int r1, out int c1, out int r2, out _))
                {
                    continue;
                }

                foreach (MarkupNode column in RedactionSupport.ChildrenNamed(filter, "filterColumn").ToList())
                {
                    int col = c1 + (int.TryParse(column.GetAttribute("colId"), NumberStyles.None, CultureInfo.InvariantCulture, out int id) ? id : 0);
                    if (!column.ChildElements.Any() || !op.References.Dirty(new SheetArea(sheet.Index, r1 + 1, col, Math.Max(r1 + 1, r2), col)))
                    {
                        continue;
                    }

                    foreach (MarkupNode criteria in column.ChildElements.ToList())
                    {
                        criteria.Remove();
                    }

                    if (column.GetAttribute("hiddenButton") is null && column.GetAttribute("showButton") is null)
                    {
                        column.Remove();
                    }

                    op.Report.Add("region-filter", part, 1);
                }
            }

            foreach (MarkupNode sort in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "sortCondition").ToList())
            {
                if (sort.GetAttribute("customList") is not null && sort.GetAttribute("ref") is { } reference
                    && CellRangeRegion.TryParse(reference, out int r1, out int c1, out int r2, out int c2) && op.References.Dirty(new SheetArea(sheet.Index, r1, c1, r2, c2)))
                {
                    sort.RemoveAttribute("customList");
                    op.Report.Add("region-filter", part, 1);
                }
            }
        }
    }

    // Data validation and conditional formatting that apply to nothing but removed cells go with them: their lists, prompts and compared
    // values describe what was there.
    private static void Rules(Operation op, SheetState sheet)
    {
        foreach (MarkupNode rule in RedactionSupport.Descendants(sheet.Doc.Root).Where(static e => e.LocalNameString is "dataValidation" or "conditionalFormatting").ToList())
        {
            string? sqref = rule.GetAttribute("sqref") ?? RedactionSupport.ChildrenNamed(rule, "sqref").Select(static e => e.InnerText).FirstOrDefault();
            if (sqref is null || !Within(sheet, sqref))
            {
                continue;
            }

            Count(sheet, sqref);
            MarkupNode container = rule.Parent;
            rule.Remove();
            op.Report.Add("region-rule", sheet.Part, 1);
            if (container.LocalNameString is "dataValidations" or "conditionalFormattings")
            {
                Prune(container);
            }
        }
    }

    // Removes a list that has become empty, and the extension that held it; updates the count of one that has not.
    private static void Prune(MarkupNode container)
    {
        Nesting.Check();
        int left = container.ChildElements.Count();
        if (left > 0)
        {
            if (container.GetAttribute("count") is not null)
            {
                container.SetAttribute("count", left.ToString(CultureInfo.InvariantCulture));
            }

            return;
        }

        MarkupNode parent = container.Parent;
        container.Remove();
        if (parent.LocalNameString is "ext" or "extLst" && !parent.ChildElements.Any())
        {
            Prune(parent);
        }
    }

    private static bool Within(SheetState sheet, string sqref)
    {
        string[] pieces = sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return pieces.Length > 0 && pieces.All(piece => CellRangeRegion.TryParse(piece, out int r1, out int c1, out int r2, out int c2)
            && sheet.Regions.Exists(r => r.Area.Contains(r1, c1) && r.Area.Contains(r2, c2)));
    }

    // Links, scenario values, smart tags, comments, notes and drawings that sit on removed cells.
    private static void Annotations(Operation op, SheetState sheet)
    {
        MarkupNode root = sheet.Doc.Root;
        foreach (MarkupNode link in RedactionSupport.Descendants(root).Where(static e => RedactionSupport.Is(e, NsKind.Sml, "hyperlink")).ToList())
        {
            if (link.GetAttribute("ref") is { } sqref && Count(sheet, sqref))
            {
                MarkupNode container = link.Parent;
                link.Remove();
                op.Report.Add("region-link", sheet.Part, 1);
                if (!container.ChildElements.Any())
                {
                    container.Remove(); // an empty hyperlinks element is not valid
                }
            }
        }

        foreach (MarkupNode input in RedactionSupport.Descendants(root).Where(static e => e.LocalNameString is "inputCells" or "cellSmartTag").ToList())
        {
            if (input.GetAttribute("r") is not { } sqref || !Count(sheet, sqref))
            {
                continue;
            }

            MarkupNode container = input.Parent;
            input.Remove();
            op.Report.Add("region-scenario", sheet.Part, 1);
            if (container.LocalNameString == "scenario")
            {
                container.RemoveAttribute("count");
                if (!container.ChildElements.Any())
                {
                    MarkupNode scenarios = container.Parent;
                    container.Remove();
                    scenarios.RemoveAttribute("current");
                    scenarios.RemoveAttribute("show");
                    if (!scenarios.ChildElements.Any())
                    {
                        scenarios.Remove();
                    }
                }
            }
            else if (!container.ChildElements.Any())
            {
                container.Remove();
            }
        }

        foreach (Relationship rel in op.Package.GetRelationships(sheet.Part).ToList())
        {
            if (RedactionSupport.Resolve(op.Package, sheet.Part, rel) is not { } target)
            {
                continue;
            }

            if (rel.Type.EndsWith("/comments", StringComparison.Ordinal))
            {
                Comments(op, sheet, target, "comment");
            }
            else if (rel.Type.EndsWith("/vmlDrawing", StringComparison.Ordinal))
            {
                VmlNotes(op, sheet, target);
            }
            else if (rel.Type.EndsWith("/drawing", StringComparison.Ordinal))
            {
                Drawing(op, sheet, target);
            }
            else if (rel.Type.EndsWith("/threadedComment", StringComparison.Ordinal))
            {
                Comments(op, sheet, target, "threadedComment");
            }
        }
    }

    private static void Comments(Operation op, SheetState sheet, string part, string element)
    {
        MarkupDocument? doc = RedactionSupport.Load(op.Package, part, op.Limits);
        if (doc is null || doc.Root.IsNull)
        {
            op.Report.Unchecked("redaction.region-failed", part, "The comments of the sheet could not be read.");
            return;
        }

        int n = 0;
        foreach (MarkupNode c in RedactionSupport.Descendants(doc.Root).Where(e => e.LocalNameString == element).ToList())
        {
            if (c.GetAttribute("ref") is { } address && Count(sheet, address))
            {
                c.Remove();
                n++;
            }
        }

        RedactionSupport.Save(op.Package, part, doc);
        op.Report.Add("region-comment", part, n);
    }

    // The legacy drawing draws one shape per note; ClientData names the note's cell (zero-based row and column).
    private static void VmlNotes(Operation op, SheetState sheet, string part)
    {
        MarkupDocument? doc = RedactionSupport.Load(op.Package, part, op.Limits);
        if (doc is null || doc.Root.IsNull)
        {
            op.Report.Unchecked("redaction.region-failed", part, "A drawing of the sheet could not be read.");
            return;
        }

        int n = 0;
        foreach (MarkupNode shape in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "shape").ToList())
        {
            MarkupNode data = RedactionSupport.ChildrenNamed(shape, "ClientData").FirstOrDefault();
            if (data.IsNull)
            {
                continue;
            }

            string? row = RedactionSupport.ChildrenNamed(data, "Row").Select(static e => e.InnerText).FirstOrDefault();
            string? col = RedactionSupport.ChildrenNamed(data, "Column").Select(static e => e.InnerText).FirstOrDefault();
            if (int.TryParse(row, out int r) && int.TryParse(col, out int c) && sheet.In(r + 1, c + 1))
            {
                shape.Remove();
                n++;
            }
        }

        RedactionSupport.Save(op.Package, part, doc);
        op.Report.Add("region-comment", part, n);
    }

    private static void BlankSharedStrings(OpcPackage package, string workbookPart, HashSet<int> cleared, RedactionReport report, OfficeLimits limits)
    {
        // An entry still used by a remaining cell must stay.
        var stillUsed = new HashSet<int>();
        foreach (string sheetPart in package.Parts.Where(static p => p.ContentType.Contains("worksheet+xml", StringComparison.Ordinal)).Select(static p => p.Name).ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(package, sheetPart, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            foreach (MarkupNode c in RedactionSupport.Descendants(doc.Root).Where(static e => RedactionSupport.Is(e, NsKind.Sml, "c")))
            {
                CollectSharedString(c, stillUsed);
            }
        }

        foreach (string part in RedactionSupport.RelatedParts(package, workbookPart, "/sharedStrings"))
        {
            MarkupDocument? doc = RedactionSupport.Load(package, part, limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            int index = 0;
            int n = 0;
            foreach (MarkupNode si in doc.Root.ChildElements.ToList())
            {
                if (si.LocalNameString != "si")
                {
                    continue;
                }

                if (cleared.Contains(index) && !stillUsed.Contains(index))
                {
                    foreach (MarkupNode c in si.ChildElements.ToList())
                    {
                        c.Remove();
                    }

                    string p = RedactionSupport.Prefix(si);
                    si.AppendXml(Encoding.UTF8.GetBytes($"<{p}t/>"));
                    n++;
                }

                index++;
            }

            RedactionSupport.Save(package, part, doc);
            report.Add("region-shared-string", part, n);
        }
    }

    private static void DropCalcChain(OpcPackage package, string workbookPart)
    {
        var rels = package.GetRelationships(workbookPart).ToList();
        if (rels.RemoveAll(static r => r.Type.EndsWith("/calcChain", StringComparison.Ordinal)) > 0)
        {
            package.SetRelationships(workbookPart, rels);
        }
    }
}
