using RecursiveAI.OneDocument.NumberFormats;
using System.Linq;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Spreadsheets;

// A workbook rebuilds text: formulas are calculated again and number formats write text of their own. Before the matches are removed, a
// formula whose stored or calculated result shows one is replaced by that result, and so is a value that shows one only through its format.
// Afterwards the written file is calculated, without changing it, and every result is searched.
internal static class FormulaRedaction
{
    private const int MaxNamed = 100;

    // Functions whose answer comes from outside the file.
    private static readonly HashSet<string> Outside = new(StringComparer.OrdinalIgnoreCase)
    {
        "WEBSERVICE", "FILTERXML", "RTD", "STOCKHISTORY", "CALL", "REGISTER.ID", "PY", "TRANSLATE", "DETECTLANGUAGE", "IMAGE", "CELL", "INFO",
        "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET", "CUBESETCOUNT", "CUBEVALUE",
    };

    private readonly record struct Seen(string Raw, string Shown, bool Date = false);

    private static Calc.RecalcOptions Options() => new() { Full = true, RunningSums = true };

    public static byte[]? Prepare(byte[] staged, RedactionContext ctx, CancellationToken cancellationToken)
    {
        using Workbook calculated = Open(staged, ctx);
        var stored = new Dictionary<(int Sheet, int Row, int Column), (Seen Seen, bool Formula)>();
        foreach ((int sheet, int row, int column, CellFormula? formula) in Cells(calculated))
        {
            stored[(sheet, row, column)] = (Read(calculated.Sheets[sheet][row, column]), formula is not null);
        }

        // What a conditional format would show counts too, whichever of its rules holds.
        var differential = new HashSet<string>(StringComparer.Ordinal);
        using (OpcPackage package = OpcPackage.Open(new MemoryStream(staged), new OpenContext(ctx.Limits), leaveOpen: false))
        {
            foreach (string part in package.Parts.Select(static p => p.Name).Where(static n => n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
            {
                if (RedactionSupport.Load(package, part, ctx.Limits) is { } doc && !doc.Root.IsNull && doc.Root.LocalNameString is "styleSheet" or "worksheet")
                {
                    differential.UnionWith(ShownValues.DifferentialCodes(doc.Root));
                }
            }
        }

        calculated.Recalculate(Options(), cancellationToken);
        var hits = new Dictionary<(int Sheet, int Row, int Column), (string Text, bool General)>();
        var arrays = new List<(int Sheet, int Row, int Column, CellRange Range)>();
        foreach ((int sheet, int row, int column, CellFormula? formula) in Cells(calculated))
        {
            Seen after = Read(calculated.Sheets[sheet][row, column]);
            bool known = stored.TryGetValue((sheet, row, column), out (Seen Seen, bool Formula) before);
            (string Text, bool General)? hit = known ? Hit(before.Seen, before.Formula, ctx) : null;
            if (formula is not null || !known)
            {
                hit ??= Hit(after, true, ctx);
            }

            // Where a link leads is put together by its formula and shown by no cell.
            if (hit is null && formula is not null && Targets(calculated, sheet, row, column, formula.Text).Exists(t => t is not null && ctx.Find(t) >= 0))
            {
                hit = (after.Raw, false);
            }

            if (hit is null && differential.Count > 0)
            {
                CellValue value = calculated.Sheets[sheet][row, column].Value;
                string? shown = value.Kind == CellValueKind.Number ? ShownValues.UnderAny(differential, value.ToString(), true, ctx.Matches)
                    : value.Kind == CellValueKind.Text ? ShownValues.UnderAny(differential, calculated.Sheets[sheet][row, column].Text, false, ctx.Matches)
                    : null;
                hit = shown is null ? null : (shown, true);
            }

            if (hit is { } h)
            {
                hits[(sheet, row, column)] = h;
            }

            if (formula is { Kind: CellFormulaKind.Array or CellFormulaKind.DataTable, Reference: { } reference } && CellRange.TryParse(reference, out CellRange range))
            {
                arrays.Add((sheet, row, column, range));
            }
        }

        // A cell a spill filled has no formula of its own and is not stored as one; its array is what gets replaced.
        var frozen = arrays.Where(a => hits.Keys.Any(k => Inside(a.Sheet, a.Range, k))).ToList();
        if (hits.Count == 0)
        {
            return null;
        }

        using Workbook edit = Open(staged, ctx);
        bool formatted = false;
        var cells = new List<(int Sheet, int Row, int Column)>();
        foreach ((int sheet, CellRange range) in frozen.Select(static a => (a.Sheet, a.Range)))
        {
            Worksheet ws = edit.Sheets[sheet];
            var keep = new List<(int Row, int Column, CellValue Value, string Text)>();
            foreach ((int row, int column) in Within(ws, range))
            {
                Cell cell = ws[row, column];
                keep.Add((row, column, cell.Value, cell.Text));
            }

            var anchor = frozen.First(a => a.Sheet == sheet && a.Range.Equals(range));
            ws[anchor.Row, anchor.Column].FormulaDetail = null;
            foreach ((int row, int column, CellValue value, string text) in keep)
            {
                if (hits.ContainsKey((sheet, row, column)))
                {
                    continue;
                }

                if (value.Kind == CellValueKind.Text)
                {
                    ws[row, column].SetString(text);
                }
                else if (!value.IsEmpty)
                {
                    ws[row, column].Value = value;
                }
            }

            cells.Add((sheet, anchor.Row, anchor.Column));
            ctx.Report.Add("formula-replaced", ws.Name + "!" + range, 1);
        }

        foreach (((int sheet, int row, int column), (string text, bool general)) in hits)
        {
            Worksheet ws = edit.Sheets[sheet];
            Cell cell = ws[row, column];
            bool formula = cell.FormulaDetail is not null;
            bool inArray = frozen.Any(a => Inside(a.Sheet, a.Range, (sheet, row, column)));
            if (formula)
            {
                cell.FormulaDetail = null;
            }

            cell.SetString(text);
            if (general)
            {
                ws.Range(cell.Address.ToString()).NumberFormat = "General";
                formatted = true;
            }

            cells.Add((sheet, row, column));
            if (!inArray)
            {
                ctx.Report.Add(formula ? "formula-replaced" : "formatted-value", ws.Name + "!" + cell.Address, 1);
            }
        }

        using var saved = new MemoryStream();
        edit.SaveAs(saved, edit.Format, cancellationToken);
        byte[] output = DropColumnFormulas(saved.ToArray(), edit, cells, ctx);

        // A pivot cache built from a replaced value keeps the bare number, which its own format can show again.
        if (formatted)
        {
            foreach (string part in Parts(output, ctx, "pivotCacheDefinition"))
            {
                ctx.Report.Unchecked("redaction.pivot-cache-source", part, "A value shown through its number format was replaced; this pivot cache may still hold the number.");
            }
        }

        return output;
    }

    public static void Check(byte[] output, RedactionContext ctx, CancellationToken cancellationToken)
    {
        using Workbook workbook = Open(output, ctx);
        var registry = FunctionRegistry.CreateDefault();
        int named = 0;

        // What a formula has stored is searched with the rest of the file. One that cannot be calculated here is noted, and only one without
        // a stored result leaves nothing to look at.
        void Uncalculated(string location, bool stored)
        {
            if (named++ < MaxNamed)
            {
                if (stored)
                {
                    ctx.Report.Gap("redaction.formula-not-calculated", location, "The formula cannot be calculated here. What it has stored was checked; the application may show something else when it calculates.");
                }
                else
                {
                    ctx.Report.Unchecked("redaction.unchecked", location, "The formula cannot be calculated here and has no stored result, so what it shows is not checked.");
                }
            }
        }

        var formulas = new List<(int Sheet, int Row, int Column, bool Stored)>();
        foreach ((int sheet, int row, int column, CellFormula? formula) in Cells(workbook))
        {
            if (formula is null)
            {
                continue;
            }

            bool stored = !workbook.Sheets[sheet][row, column].Value.IsEmpty;
            formulas.Add((sheet, row, column, stored));
            if (formula.Text.Length > 0 && !CanCalculate(formula.Text, workbook, registry))
            {
                Uncalculated(workbook.Sheets[sheet].Name + "!" + new CellAddress(row, column), stored);
            }
        }

        RecalculationCheck(workbook, ctx, cancellationToken);
        foreach ((int sheet, int row, int column, CellFormula? _) in Cells(workbook))
        {
            Cell cell = workbook.Sheets[sheet][row, column];
            Seen seen = Read(cell);
            foreach (string text in (string[])[seen.Shown, seen.Raw])
            {
                if (ctx.Find(text) is var match and >= 0)
                {
                    ctx.Report.Survivor(workbook.Sheets[sheet].Name + "!" + cell.Address + " (calculated)", match);
                    break;
                }
            }
        }

        foreach ((int sheet, int row, int column, bool stored) in formulas)
        {
            CellValue value = workbook.Sheets[sheet][row, column].Value;
            if (value.Kind == CellValueKind.Error && value.Error == CellError.Name)
            {
                Uncalculated(workbook.Sheets[sheet].Name + "!" + new CellAddress(row, column), stored);
            }
        }

        void Link(string where, int sheet, int row, int column, string? formula)
        {
            foreach (string? target in Targets(workbook, sheet, row, column, formula))
            {
                if (target is null)
                {
                    ctx.Report.Unchecked("redaction.unchecked", where, "Where this HYPERLINK formula leads cannot be worked out here, so it is not checked.");
                }
                else if (ctx.Find(target) is var match and >= 0)
                {
                    ctx.Report.Survivor(where + " (link target)", match);
                }
            }
        }

        foreach ((int sheet, int row, int column, bool _) in formulas)
        {
            Link(workbook.Sheets[sheet].Name + "!" + new CellAddress(row, column), sheet, row, column, workbook.Sheets[sheet].Store.GetFormula(row, column)?.Text);
        }

        if (workbook.Sheets.Count == 0)
        {
            return;
        }

        foreach (var name in workbook.Names.Where(static n => !n.IsBuiltIn))
        {
            Link("name " + name.Name, name.Scope is { } scope ? workbook.Sheets.ToList().IndexOf(scope) : 0, 1, 1, name.Formula);
        }

        // Formulas outside the cells that show or list what they give.
        var others = workbook.Names.Where(static n => !n.IsBuiltIn).Select(n => (Where: "name " + n.Name, n.Formula, Sheet: n.Scope ?? workbook.Sheets[0], Row: 1, Column: 1))
            .Concat(PartFormulas(output, workbook, ctx));
        foreach ((string where, string formula, Worksheet ws, int row, int column) in others.ToArray())
        {
            if (TooLargeToRead(formula, workbook))
            {
                PastLimit(ctx, where);
                continue;
            }

            if (!CanCalculate(formula, workbook, registry))
            {
                // It stores no result of its own; what it lists is in cells, which are searched.
                Uncalculated(where, true);
                continue;
            }

            CalcValue value = workbook.EvaluateFormula(formula, ws, row, column, out bool limited);
            if (limited)
            {
                PastLimit(ctx, where);
            }

            IEnumerable<CalcValue> values = [value];
            if (value.Array is { } array)
            {
                values = Enumerable.Range(0, array.Rows).SelectMany(r => Enumerable.Range(0, array.Columns).Select(c => array[r, c]));
            }

            foreach (CalcValue v in values)
            {
                if (v.Kind is ValueKind.Text or ValueKind.Number && ctx.Find(v.ToString()) is var match and >= 0)
                {
                    ctx.Report.Survivor(where + " (calculated)", match);
                    break;
                }
            }
        }
    }

    // What each HYPERLINK of a formula leads to (its first argument), worked out in the formula's cell; null where that cannot be done.
    private static List<string?> Targets(Workbook workbook, int sheet, int row, int column, string? formula)
    {
        var targets = new List<string?>();
        if (formula is null || !formula.Contains("HYPERLINK", StringComparison.OrdinalIgnoreCase)
            || !FormulaParser.TryParse(formula, out FormulaNode? tree, out _, new FormulaParserOptions { Limits = workbook.Limits }) || tree is null)
        {
            return targets;
        }

        var pending = new Stack<FormulaNode>([tree]);
        while (pending.TryPop(out FormulaNode? node))
        {
            if (node is FunctionCallNode call && call.Name.Equals("HYPERLINK", StringComparison.OrdinalIgnoreCase) && call.Children.Count > 0)
            {
                CalcValue value = workbook.EvaluateFormula(FormulaPrinter.Print(call.Children[0]), workbook.Sheets[sheet], row, column, out bool limited);
                targets.Add(!limited && value.Kind is ValueKind.Text or ValueKind.Number or ValueKind.Boolean ? value.ToString() : null);
            }

            foreach (FormulaNode child in node.Children)
            {
                pending.Push(child);
            }
        }

        return targets;
    }

    private static void RecalculationCheck(Workbook workbook, RedactionContext ctx, CancellationToken cancellationToken)
    {
        Calc.RecalcResult result = workbook.Recalculate(Options(), cancellationToken);
        foreach (string cell in result.LimitCells.Distinct(StringComparer.Ordinal).Order(StringComparer.Ordinal).Take(MaxNamed))
        {
            PastLimit(ctx, cell);
        }

        if (result.CircularCells > 0 || result.UnsettledCycles > 0)
        {
            ctx.Report.Gap("redaction.formula-not-calculated", "/", "Circular formulas do not settle. What they have stored was checked; the application may show something else when it calculates.");
        }
    }

    private static void PastLimit(RedactionContext ctx, string location) =>
        ctx.Report.Unchecked("redaction.unchecked", location, "The formula ran into a calculation limit here, so what the application shows for it was not checked.");

    // Whether the formula is too long or too deeply nested to be read.
    private static bool TooLargeToRead(string formula, Workbook workbook)
    {
        try
        {
            return !FormulaParser.TryParse(formula, out _, out FormulaSyntaxError error, new FormulaParserOptions { Limits = workbook.Limits })
                && error.Code is "formula.too-deep" or "formula.too-long";
        }
        catch (OfficeLimitException)
        {
            return true;
        }
    }

    // Data validation lists and table column formulas, read from the parts.
    private static List<(string Where, string Formula, Worksheet Sheet, int Row, int Column)> PartFormulas(byte[] output, Workbook workbook, RedactionContext ctx)
    {
        var found = new List<(string, string, Worksheet, int, int)>();
        using OpcPackage package = OpcPackage.Open(new MemoryStream(output), new OpenContext(ctx.Limits), leaveOpen: false);
        foreach (IPackagePart part in package.Parts)
        {
            if (RedactionSupport.Load(package, part.Name, ctx.Limits) is not { } doc || doc.Root.IsNull || doc.Root.LocalNameString is not ("worksheet" or "table"))
            {
                continue;
            }

            bool table = doc.Root.LocalNameString == "table";
            CellRange area = default;
            if (table && !CellRange.TryParse(RedactionSupport.Attr(doc.Root, "ref") ?? string.Empty, out area))
            {
                continue;
            }

            foreach (MarkupNode e in RedactionSupport.Descendants(doc.Root))
            {
                string name = e.LocalNameString;
                if (table ? name is "calculatedColumnFormula" or "totalsRowFormula" : name == "formula1" && RedactionSupport.Attr(e.Parent, "type") == "list")
                {
                    int row = table ? area.TopLeft.Row + 1 : 1;
                    found.Add((part.Name, e.InnerText, workbook.Sheets[0], row, table ? area.TopLeft.Column : 1));
                }
            }
        }

        return found;
    }

    // A table's column formula would fill the replaced cells again.
    private static byte[] DropColumnFormulas(byte[] output, Workbook workbook, List<(int Sheet, int Row, int Column)> cells, RedactionContext ctx)
    {
        var tables = workbook.Sheets.SelectMany(static (s, i) => s.Tables.Select(t => (Sheet: i, t.Name, t.Range))).ToList();
        var touched = tables.Where(t => cells.Exists(c => Inside(t.Sheet, t.Range, c)))
            .ToDictionary(static t => t.Name, t => cells.Where(c => Inside(t.Sheet, t.Range, c)).Select(c => c.Column - t.Range.TopLeft.Column).ToHashSet(), StringComparer.OrdinalIgnoreCase);
        if (touched.Count == 0)
        {
            return output;
        }

        using OpcPackage package = OpcPackage.Open(new MemoryStream(output), new OpenContext(ctx.Limits), leaveOpen: false);
        foreach (IPackagePart part in package.Parts.ToArray())
        {
            if (RedactionSupport.Load(package, part.Name, ctx.Limits) is not { } doc || doc.Root.IsNull || doc.Root.LocalNameString != "table"
                || !touched.TryGetValue(RedactionSupport.Attr(doc.Root, "name") ?? string.Empty, out HashSet<int>? columns))
            {
                continue;
            }

            MarkupNode[] all = [.. RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "tableColumn")];
            foreach (int index in columns.Where(i => i >= 0 && i < all.Length))
            {
                foreach (MarkupNode formula in RedactionSupport.Descendants(all[index]).Where(static e => e.LocalNameString is "calculatedColumnFormula" or "totalsRowFormula").ToArray())
                {
                    formula.Remove();
                    ctx.Report.Add("formula-replaced", part.Name, 1);
                }

                if (all[index].GetAttribute("totalsRowFunction") is not null)
                {
                    all[index].RemoveAttribute("totalsRowFunction");
                }
            }

            RedactionSupport.Save(package, part.Name, doc);
        }

        if (!package.IsModified)
        {
            return output;
        }

        using var written = new MemoryStream();
        package.WriteTo(written);
        return written.ToArray();
    }

    private static List<string> Parts(byte[] output, RedactionContext ctx, string root)
    {
        using OpcPackage package = OpcPackage.Open(new MemoryStream(output), new OpenContext(ctx.Limits), leaveOpen: false);
        return [.. package.Parts.Where(p => RedactionSupport.Load(package, p.Name, ctx.Limits) is { } doc && !doc.Root.IsNull && doc.Root.LocalNameString == root).Select(static p => p.Name)];
    }

    private static Workbook Open(byte[] bytes, RedactionContext ctx) => Workbook.Open(new MemoryStream(bytes, writable: false), new OpenContext(ctx.Limits));

    private static List<(int Sheet, int Row, int Column, CellFormula? Formula)> Cells(Workbook workbook)
    {
        var cells = new List<(int, int, int, CellFormula?)>();
        for (int i = 0; i < workbook.Sheets.Count; i++)
        {
            Worksheet ws = workbook.Sheets[i];
            if (ws.Kind != SheetKind.Worksheet)
            {
                continue;
            }

            foreach (CellRowView row in ws.Store.EnumerateRows())
            {
                for (int k = 0; k < row.Count; k++)
                {
                    cells.Add((i, row.Row, row.ColumnAt(k), row.FormulaAt(k)));
                }
            }
        }

        return cells;
    }

    private static IEnumerable<(int Row, int Column)> Within(Worksheet ws, CellRange range)
    {
        foreach (CellRowView row in ws.Store.EnumerateRows())
        {
            if (row.Row < range.TopLeft.Row || row.Row > range.BottomRight.Row)
            {
                continue;
            }

            for (int k = 0; k < row.Count; k++)
            {
                if (row.ColumnAt(k) >= range.TopLeft.Column && row.ColumnAt(k) <= range.BottomRight.Column)
                {
                    yield return (row.Row, row.ColumnAt(k));
                }
            }
        }
    }

    private static bool Inside(int sheet, CellRange range, (int Sheet, int Row, int Column) cell) =>
        cell.Sheet == sheet && cell.Row >= range.TopLeft.Row && cell.Row <= range.BottomRight.Row && cell.Column >= range.TopLeft.Column && cell.Column <= range.BottomRight.Column;

    private static Seen Read(Cell cell)
    {
        CellValue value = cell.Value;
        string raw = value.Kind == CellValueKind.Text ? cell.Text : value.IsEmpty ? string.Empty : value.ToString();
        if (cell.IsIsoDate && ShownValues.IsoSerial(raw, cell.Sheet.Workbook.DateSystem, out double serial))
        {
            // Under General an application still shows a date.
            NumberFormat format = cell.Sheet.Workbook.Styles.GetNumberFormat(cell.StyleIndex);
            string shown = (format.IsDateTime ? format : NumberFormat.Parse("m/d/yyyy")).Format(serial, new FormatOptions(cell.Sheet.Workbook.DateSystem));
            return new Seen(raw, shown, true);
        }

        return new Seen(raw, value.IsEmpty ? string.Empty : cell.FormattedText);
    }

    // What to write in the cell so that the ordinary passes remove the match, or null. A value without a formula is left to them unless only
    // its format shows the match, or the format would write the match around the mark.
    private static (string Text, bool General)? Hit(Seen seen, bool formula, RedactionContext ctx)
    {
        if (seen.Shown != seen.Raw && ctx.Find(seen.Shown) >= 0)
        {
            return (seen.Shown, true);
        }

        return (formula || seen.Date) && ctx.Find(seen.Raw) >= 0 ? (seen.Raw, false) : null;
    }

    private static bool CanCalculate(string formula, Workbook workbook, FunctionRegistry registry)
    {
        if (!FormulaParser.TryParse(formula, out FormulaNode? tree, out _, new FormulaParserOptions { Limits = workbook.Limits }) || tree is null)
        {
            return false;
        }

        var pending = new Stack<FormulaNode>();
        pending.Push(tree);
        while (pending.TryPop(out FormulaNode? node))
        {
            SheetPrefix? prefix = node switch
            {
                CellReferenceNode c => c.Prefix,
                AreaReferenceNode a => a.Prefix,
                NameNode n => n.Prefix,
                _ => null,
            };
            if (prefix?.Workbook is not null)
            {
                return false;
            }

            if (node is FunctionCallNode call && (Outside.Contains(call.Name)
                || (!registry.TryGet(call.Name, out _) && call.Name.ToUpperInvariant() is not ("INDIRECT" or "OFFSET") && !call.Name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase)
                    && !workbook.Names.Any(n => string.Equals(n.Name, call.Name, StringComparison.OrdinalIgnoreCase)))))
            {
                return false;
            }

            foreach (FormulaNode child in node.Children)
            {
                pending.Push(child);
            }
        }

        return true;
    }
}
