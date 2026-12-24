using System.Collections.Frozen;
using System.Linq;
using RecursiveAI.OneDocument.Calc;

namespace RecursiveAI.OneDocument.Spreadsheets.Biff;

// What the place of an operand asks for: a reference, a value, or either (where a reference stays one).
internal enum Wanted
{
    Reference,
    Value,
    Either,
}

/// <summary>
/// The token class of each operand and call in a binary formula ([MS-XLS] §2.5.198.44, [MS-XLSB] §2.5.98), shared by the .xls and .xlsb
/// writers. The grammar of [MS-XLS] §2.5.198.17 only says whether a parameter takes a reference, so the class per parameter below is the one
/// Excel 16.0.20625 writes in its own files. An array context starts at a parameter that works on whole arrays and lasts below it; in it,
/// what would be a value is an array.
/// </summary>
internal static class FormulaClasses
{
    // [MS-XLS] §2.5.198.44 PtgDataType, in bits 5 and 6 of the token.
    public const int Reference = 0x20;
    public const int Value = 0x40;
    public const int Array = 0x60;

    private static readonly FrozenSet<string> Volatile = new[] { "NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT", "INFO", "CELL", "RANDARRAY", "FORMULATEXT", "SHEET", "SHEETS" }
        .ToFrozenSet(StringComparer.OrdinalIgnoreCase);

    private static readonly FrozenSet<string> ReturnsReference = new[] { "IF", "INDEX", "CHOOSE", "OFFSET", "INDIRECT", "XLOOKUP", "ANCHORARRAY" }.ToFrozenSet(StringComparer.OrdinalIgnoreCase);

    // Newer functions whose result can be several values. Where an array is accepted Excel writes the call on arrays; written for one value
    // it reads the call as @NAME(...) and keeps only one of its values.
    private static readonly FrozenSet<string> ReturnsArray = new[]
    {
        "BYCOL", "BYROW", "CHOOSECOLS", "CHOOSEROWS", "DROP", "EXPAND", "FILTER", "GROUPBY", "HSTACK", "LET", "MAKEARRAY", "MAP", "MODE.MULT", "MUNIT", "PIVOTBY", "RANDARRAY", "REGEXEXTRACT", "TRIMRANGE",
        "SCAN", "SEQUENCE", "SORT", "SORTBY", "TAKE", "TEXTSPLIT", "TOCOL", "TOROW", "UNIQUE", "VSTACK", "WRAPCOLS", "WRAPROWS",
    }.ToFrozenSet(StringComparer.OrdinalIgnoreCase);

    // Two functions Excel writes bare in .xlsx and with the prefix in the binary formats.
    public static string BinaryPrefix(string function) =>
        function.Equals("NETWORKDAYS.INTL", StringComparison.OrdinalIgnoreCase) || function.Equals("WORKDAY.INTL", StringComparison.OrdinalIgnoreCase)
            ? "_xlfn." : FutureFunctions.PrefixFor(function);

    public static bool IsVolatile(string function) => Volatile.Contains(function);

    /// <summary>The class of a token that names a reference: a reference wherever one is accepted, else its value or all its values.</summary>
    public static int Operand(Wanted wanted, bool array) => wanted != Wanted.Value ? Reference : array ? Array : Value;

    /// <summary>
    /// The class of a call. Where a reference or an array is accepted, a function that can return a reference is written as one and a newer
    /// function that can return several values is written on arrays.
    /// </summary>
    public static int Call(string function, Wanted wanted, bool array) =>
        wanted != Wanted.Value && ReturnsReference.Contains(function) ? Reference
        : array || (wanted != Wanted.Value && ReturnsArray.Contains(function)) ? Array
        : Value;

    /// <summary>What an argument of a call is asked for. A function the table does not know takes a reference or a value.</summary>
    public static (Wanted Wanted, bool Array) Argument(string function, int index, int count, bool array, bool arrayFormula)
    {
        char kind = ParameterClasses.Of(function, index, count);

        return kind switch
        {
            'v' => (Wanted.Value, array),
            'w' => (Wanted.Value, arrayFormula),
            'n' => (Wanted.Either, false),
            'e' => (Wanted.Either, true),
            'a' => (Wanted.Value, true),
            _ => (Wanted.Either, array || arrayFormula),
        };
    }
}
