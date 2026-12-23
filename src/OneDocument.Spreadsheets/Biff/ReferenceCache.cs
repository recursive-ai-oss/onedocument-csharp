using RecursiveAI.OneDocument.Calc;

namespace RecursiveAI.OneDocument.Spreadsheets.Biff;

/// <summary>
/// What Excel writes in front of a union, an intersection or a range built by an operator: <c>PtgMemArea</c> with the areas it covers,
/// <c>PtgMemErr</c> where it gives no usable reference, and <c>PtgMemFunc</c> where it has to be worked out ([MS-XLS] §2.5.198.69 to
/// §2.5.198.71, [MS-XLSB] §2.5.98.70 to §2.5.98.72). Without them Excel reads such a reference inside an array computation as <c>#VALUE!</c>.
/// Shared by the .xls and .xlsb writers.
/// </summary>
internal static class ReferenceCache
{
    public const int Area = 0x06;
    public const int Error = 0x07;
    public const int Function = 0x09;

    // More areas than this are not worth caching; the reference is then worked out.
    private const int MaxAreas = 1024;

    public static bool IsReferenceOperator(BinaryOperator op) => op is BinaryOperator.Range or BinaryOperator.Intersect or BinaryOperator.Union;

    /// <summary>
    /// Picks the token for a reference expression. <paramref name="cache"/> is false where the areas depend on where the formula is used
    /// (names, conditional formats, validations). Rows and columns are zero-based.
    /// </summary>
    public static int Classify(FormulaNode node, bool cache, bool wantsReference, int lastRow, int lastColumn, out List<(int Row1, int Row2, int Column1, int Column2)> areas, out int error)
    {
        error = 0;
        areas = [];
        if (!cache || Collect(node, lastRow, lastColumn) is not { } found)
        {
            return Function;
        }

        areas = found;
        if (found.Count == 0)
        {
            error = 0x00; // #NULL!: the ranges do not intersect.
            return Error;
        }

        if (!wantsReference && found.Count > 1)
        {
            error = 0x0F; // #VALUE!: several areas where one value is asked for.
            return Error;
        }

        return Area;
    }

    // The areas of an expression made of plain references of this sheet, or null.
    private static List<(int Row1, int Row2, int Column1, int Column2)>? Collect(FormulaNode node, int lastRow, int lastColumn)
    {
        Nesting.Check();
        switch (node)
        {
            case CellReferenceNode { Prefix: null } c:
                return [(c.Row.Index - 1, c.Row.Index - 1, c.Column.Index - 1, c.Column.Index - 1)];
            case AreaReferenceNode { Prefix: null } a:
                int r1 = a.AreaKind == AreaKind.Columns ? 0 : a.Row1.Index - 1;
                int r2 = a.AreaKind == AreaKind.Columns ? lastRow : a.Row2.Index - 1;
                int c1 = a.AreaKind == AreaKind.Rows ? 0 : a.Column1.Index - 1;
                int c2 = a.AreaKind == AreaKind.Rows ? lastColumn : a.Column2.Index - 1;
                return [(Math.Min(r1, r2), Math.Max(r1, r2), Math.Min(c1, c2), Math.Max(c1, c2))];
            case ParenNode p:
                return Collect(p.Inner, lastRow, lastColumn);
            case BinaryNode b when IsReferenceOperator(b.Operator):
                if (Collect(b.Left, lastRow, lastColumn) is not { } left || Collect(b.Right, lastRow, lastColumn) is not { } right)
                {
                    return null;
                }

                if (b.Operator == BinaryOperator.Union)
                {
                    left.AddRange(right);
                    return left.Count > MaxAreas ? null : left;
                }

                if (b.Operator == BinaryOperator.Range)
                {
                    return left.Count == 1 && right.Count == 1
                        ? [(Math.Min(left[0].Row1, right[0].Row1), Math.Max(left[0].Row2, right[0].Row2), Math.Min(left[0].Column1, right[0].Column1), Math.Max(left[0].Column2, right[0].Column2))]
                        : null;
                }

                var both = new List<(int Row1, int Row2, int Column1, int Column2)>();
                foreach ((int Row1, int Row2, int Column1, int Column2) x in left)
                {
                    foreach ((int Row1, int Row2, int Column1, int Column2) y in right)
                    {
                        (int Row1, int Row2, int Column1, int Column2) z = (Math.Max(x.Row1, y.Row1), Math.Min(x.Row2, y.Row2), Math.Max(x.Column1, y.Column1), Math.Min(x.Column2, y.Column2));
                        if (z.Row1 <= z.Row2 && z.Column1 <= z.Column2)
                        {
                            both.Add(z);
                            if (both.Count > MaxAreas)
                            {
                                return null;
                            }
                        }
                    }
                }

                return both;
            default:
                return null;
        }
    }
}
