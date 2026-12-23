using System;

namespace RecursiveAI.OneDocument.Calc;

// SpreadsheetML files do not hold the trim reference operators as typed. Excel stores A1.:B2, A1:.B2 and A1.:.B2 as calls of
// _xlfn._TRO_LEADING, _xlfn._TRO_TRAILING and _xlfn._TRO_ALL around the plain range, and cannot open a file with ":." in a formula
// (observed in Excel).
internal static class TrimFunctions
{
    // A cheap test on text or XML: without one of these pairs there is no trim operator.
    public static bool MayHaveOperator(ReadOnlySpan<char> text) => text.IndexOf(".:") >= 0 || text.IndexOf(":.") >= 0;

    public static bool MayHaveOperator(ReadOnlySpan<byte> utf8) => utf8.IndexOf(".:"u8) >= 0 || utf8.IndexOf(":."u8) >= 0;

    // The formula as a file holds it. Text without a trim reference, or that cannot be parsed, is returned as it is.
    public static string ToFileForm(string formula, OfficeLimits limits)
    {
        if (!MayHaveOperator(formula))
        {
            return formula;
        }

        var options = new FormulaParserOptions
        {
            Limits = new OfficeLimits
            {
                MaxFormulaLength = Math.Max(formula.Length, OfficeLimits.DefaultMaxFormulaLength),
                MaxFormulaDepth = Math.Max(limits.MaxFormulaDepth, OfficeLimits.DefaultMaxFormulaDepth),
            },
        };
        if (!FormulaParser.TryParse(formula, out FormulaNode? tree, out _, options) || tree is null || !tree.HasTrimReference())
        {
            return formula;
        }

        return FormulaPrinter.Print(FormulaRewriter.Rewrite(tree, Map));
    }

    // The call that stands for a trim reference, or null for any other node.
    public static FormulaNode? Map(FormulaNode node) => node switch
    {
        AreaReferenceNode { IsTrimmed: true } a => Call(a.Colon, new AreaReferenceNode(a.Prefix, a.AreaKind, a.Row1, a.Column1, a.Row2, a.Column2)),
        BinaryNode { Operator: BinaryOperator.Range, OperatorText.Length: > 1 } b => Call(b.OperatorText, new BinaryNode(b.Operator, b.Left, b.Right, ":")),
        _ => null,
    };

    // True for a call of one of the functions that stand for a trim reference in a file.
    public static bool IsCall(FormulaNode node) => node is FunctionCallNode f && f.Name.StartsWith("_TRO_", StringComparison.OrdinalIgnoreCase);

    private static FunctionCallNode Call(string colon, FormulaNode range) =>
        new(colon switch { ".:" => "_xlfn._TRO_LEADING", ":." => "_xlfn._TRO_TRAILING", _ => "_xlfn._TRO_ALL" }, [range]) { NameIsFileForm = true };
}
