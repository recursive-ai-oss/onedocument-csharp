using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Xlsb;

namespace RecursiveAI.OneDocument.Spreadsheets.Biff;

/// <summary>
/// What the formula of a conditional format or a data validation may hold in the binary formats ([MS-XLS] §2.5.198.5, §2.5.198.6 and
/// §2.5.198.9, [MS-XLSB] §2.5.98.6 and §2.5.98.8). Excel does not open a workbook with anything else in a rule, so the writers leave such a
/// rule out and report it. Shared by the .xls and .xlsb writers.
/// </summary>
internal static class RuleFormulas
{
    // What can give the source of a validation list: these pass a reference on.
    private static readonly string[] ReferenceFunctions = ["CHOOSE", "DROP", "IF", "IFERROR", "IFNA", "IFS", "INDEX", "INDIRECT", "OFFSET", "SWITCH", "TAKE", "XLOOKUP"];

    /// <summary>
    /// Returns what Excel does not take in <paramref name="formula"/>, or null. <paramref name="list"/> is true for the source of a
    /// validation list, <paramref name="biff8"/> for .xls.
    /// </summary>
    public static string? Refusal(FormulaNode formula, bool list, bool biff8)
    {
        FormulaNode root = formula;
        while (root is ParenNode paren)
        {
            root = paren.Inner;
        }

        if (list)
        {
            bool reference = root is TextNode or CellReferenceNode or AreaReferenceNode or NameNode or SpillNode or ErrorNode
                or BinaryNode { Operator: BinaryOperator.Range or BinaryOperator.Union or BinaryOperator.Intersect }
                || (root is FunctionCallNode call && ReferenceFunctions.Contains(call.Name, StringComparer.OrdinalIgnoreCase));
            if (!reference)
            {
                return "a list source that is not a reference";
            }
        }
        else if (root is AreaReferenceNode)
        {
            return "a range and nothing else";
        }

        // A list may be a range of another sheet, alone.
        bool otherSheetAllowed = list && root is AreaReferenceNode;
        string? found = null;
        FormulaRewriter.Rewrite(formula, n =>
        {
            found ??= n switch
            {
                BinaryNode { Operator: BinaryOperator.Union } => "a union",
                BinaryNode { Operator: BinaryOperator.Intersect } => "an intersection",
                ArrayConstantNode => "an array constant",
                StructuredReferenceNode => "a structured reference",
                CellReferenceNode { Prefix: not null } or ErrorNode { Prefix: not null } => "a reference to another sheet",
                AreaReferenceNode { Prefix: not null } when !otherSheetAllowed => "a reference to another sheet",
                InvokeNode => "a LAMBDA",
                FunctionCallNode f when Is(f, "LAMBDA") => "a LAMBDA",
                FunctionCallNode f when Is(f, "PY") => "a call of PY",
                // The former add-in functions are called through another book in .xls.
                FunctionCallNode f when biff8 && XlsbFunctionTable.TryGetId(f.Name, out int id) && id is >= 384 and <= 476 => "an add-in function",
                _ => null,
            };
            return null;
        });
        return found;
    }

    private static bool Is(FunctionCallNode call, string name) => FunctionCallNode.StripPrefix(call.Name).Equals(name, StringComparison.OrdinalIgnoreCase);
}
