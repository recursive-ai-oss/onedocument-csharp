using System.Globalization;
using System.Linq;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Spreadsheets;

// Works out, for the final check of a redacted workbook, what the application would compute when it opens the file. It uses the calculation
// engine and the model, and nothing of the removal.
internal static class FinalCheckFormulas
{
    // Functions whose value comes from outside the file or the session, so what the application shows cannot be known here.
    private static readonly HashSet<string> Outside = new(StringComparer.OrdinalIgnoreCase)
    {
        "RTD", "WEBSERVICE", "FILTERXML", "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET", "CUBESETCOUNT",
        "CUBEVALUE", "STOCKHISTORY", "IMAGE", "PY", "CALL", "REGISTER.ID", "HYPERLINK", "CELL", "INFO", "GETPIVOTDATA", "FIELDVALUE",
    };

    public static CheckCalculation Run(byte[] output, OfficeLimits limits, CancellationToken cancellationToken)
    {
        var calculation = new CheckCalculation();
        // Kept for as long as the check asks about stored results. It reads from memory and holds nothing else.
        Workbook workbook = Workbook.Open(new MemoryStream(output, writable: false), new OpenContext(limits), leaveOpen: false, cancellationToken);
        if (workbook.Sheets.Count == 0)
        {
            return calculation;
        }

        FunctionRegistry registry = FunctionRegistry.CreateDefault();
        var missing = new List<(int Sheet, int Row, int Column, string Formula)>();
        for (int i = 0; i < workbook.Sheets.Count; i++)
        {
            Worksheet sheet = workbook.Sheets[i];

            // A chart sheet has no cells; what its chart shows is in the chart's part, which is read.
            if (sheet.Kind == SheetKind.Chartsheet)
            {
                continue;
            }

            var cells = new List<(int Row, int Column)>();
            foreach (CellRowView row in sheet.Store.EnumerateRows())
            {
                for (int k = 0; k < row.Count; k++)
                {
                    cells.Add((row.Row, row.ColumnAt(k)));
                }
            }

            foreach ((int row, int column) in cells)
            {
                if (sheet.Store.GetFormula(row, column) is { } formula && sheet[row, column].Value.IsEmpty)
                {
                    missing.Add((i, row, column, formula.Text));
                }
            }
        }

        // The workbook is worked out once, when first needed.
        bool? settled = null;
        bool Settle()
        {
            if (settled is null)
            {
                Calc.RecalcResult result = workbook.Recalculate(new Calc.RecalcOptions { Full = true, RunningSums = true }, cancellationToken);
                settled = result.CircularCells == 0 && result.UnsettledCycles == 0 && result.LimitCells.IsEmpty;
            }

            return settled.Value;
        }

        if (missing.Count > 0)
        {
            bool unsettled = !Settle();
            foreach ((int i, int row, int column, string formula) in missing)
            {
                Worksheet sheet = workbook.Sheets[i];
                string where = sheet.Name + "!" + new CellAddress(row, column);
                Cell cell = sheet[row, column];
                CellValue value = cell.Value;
                if (unsettled || sheet.PartName is not { } part || (formula.Length > 0 && !Calculable(formula, workbook, registry))
                    || (value.Kind == CellValueKind.Error && value.Error == CellError.Name))
                {
                    calculation.Unknown.Add((where, "a formula without a stored result that cannot be worked out"));
                    continue;
                }

                calculation.Covered.Add(('/' + part.TrimStart('/'), row, column));
                if (!value.IsEmpty)
                {
                    calculation.Results.Add((where, value.Kind == CellValueKind.Text ? cell.Text : value.ToString()));
                    calculation.Results.Add((where, cell.FormattedText));
                }
            }
        }

        Worksheet? first = workbook.Sheets.FirstOrDefault(static s => s.Kind != SheetKind.Chartsheet);
        foreach (DefinedName name in workbook.Names.Where(static n => !n.IsBuiltIn))
        {
            if ((name.Scope is { Kind: not SheetKind.Chartsheet } scope ? scope : first) is { } on)
            {
                Evaluate("name " + name.Name, name.Formula, on);
            }
        }

        foreach (Worksheet sheet in workbook.Sheets.Where(static s => s.Kind != SheetKind.Chartsheet))
        {
            foreach (DataValidation validation in sheet.Validations)
            {
                if (validation.Type == DataValidationType.List && validation.Formula1 is { } list)
                {
                    Evaluate(sheet.Name + " drop-down list", list, sheet);
                }
            }
        }

        return calculation;

        // A name or a list that cannot be worked out shows an error or what cells hold, and cells are searched; only what text in the
        // formula could be put together into needs the value.
        void Evaluate(string where, string formula, Worksheet sheet)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!Calculable(formula, workbook, registry))
            {
                if (formula.Contains('"', StringComparison.Ordinal))
                {
                    calculation.Unknown.Add((where, "a formula with text in it that cannot be worked out"));
                }

                return;
            }

            CalcValue value = workbook.EvaluateFormula(formula, sheet, 1, 1, 1, 1);
            if (value.Array is { } array)
            {
                for (int r = 0; r < array.Rows; r++)
                {
                    for (int c = 0; c < array.Columns; c++)
                    {
                        Add(where, array[r, c]);
                    }
                }
            }
            else
            {
                Add(where, value);
            }
        }

        void Add(string where, CalcValue value)
        {
            if (value.Kind is ValueKind.Text or ValueKind.Number)
            {
                calculation.Results.Add((where, value.ToString()));
            }
        }
    }

    private static bool Calculable(string formula, Workbook workbook, FunctionRegistry registry)
    {
        if (!FormulaParser.TryParse(formula, out FormulaNode? tree, out _, new FormulaParserOptions { Limits = workbook.Limits }) || tree is null)
        {
            return false;
        }

        var pending = new Stack<FormulaNode>([tree]);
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
