using System;
using System.Buffers;
using System.Collections.Generic;
using System.Numerics;

namespace RecursiveAI.OneDocument.Calc;

// SpreadsheetML files do not hold every formula as it is typed. A function added after the first edition of the standard is stored with
// a prefix (FutureFunctions), the names bound by LET and LAMBDA with _xlpm., a function passed by its name to GROUPBY, BYROW and the
// like with _xleta., the operators @ and # as calls of SINGLE and ANCHORARRAY, the trim reference operators as calls of the _TRO_
// functions (TrimFunctions), and "this row" of a table as [#This Row] behind the table's name, never as @. Without these forms Excel shows #NAME? or cannot open the file (observed in Excel).
internal static class FileFormulas
{
    // The longest identifier looked at; longer than the longest function name with its prefixes.
    private const int MaxName = 48;

    private static readonly SearchValues<char> Marks = SearchValues.Create("(@#:");
    private static readonly SearchValues<byte> MarkBytes = SearchValues.Create("(@#:"u8);

    // A cheap test on text or XML, without which most formulas and parts are not parsed at all. True where a formula may have to change.
    public static bool MayNeedChange(ReadOnlySpan<char> text) => Scan(text, Marks);

    public static bool MayNeedChange(ReadOnlySpan<byte> utf8) => Scan(utf8, MarkBytes);

    // The formula as a file holds it. Text already in that form, or that cannot be parsed, is returned as it is, and so is every part of
    // a formula that needs no change. The table is the one the formula sits in, if any; without it [@Column] has no name to take and
    // stays. For a formula a file already held, only what Excel cannot read in a file at all is changed.
    public static string ToFileForm(string formula, OfficeLimits limits, string? table = null, bool loaded = false)
    {
        if (!MayNeedChange(formula))
        {
            return formula;
        }

        var options = new FormulaParserOptions
        {
            FileForm = loaded,
            Limits = new OfficeLimits
            {
                MaxFormulaLength = Math.Max(formula.Length, OfficeLimits.DefaultMaxFormulaLength),
                MaxFormulaDepth = Math.Max(limits.MaxFormulaDepth, OfficeLimits.DefaultMaxFormulaDepth),
            },
        };
        if (!FormulaParser.TryParse(formula, out FormulaNode? tree, out _, options) || tree is null)
        {
            return formula;
        }

        var bound = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        CollectBoundNames(tree, bound);
        bool changed = false;
        FormulaNode result = FormulaRewriter.Rewrite(tree, n =>
        {
            FormulaNode? replacement = null;
            switch (n)
            {
                // The printer writes these two as calls when they were not read from file text.
                case UnaryNode { Operator: '@', IsFileForm: false }:
                case SpillNode { IsFileForm: false }:
                    changed = true;
                    break;
                case StructuredReferenceNode reference:
                    replacement = ThisRow(reference, table);
                    break;
                case FunctionCallNode call when !loaded:
                    replacement = Call(call, bound);
                    break;
                default:
                    replacement = TrimFunctions.Map(n);
                    break;
            }

            changed |= replacement is not null;
            return replacement;
        });
        return changed ? FormulaPrinter.Print(result) : formula;
    }

    // True for text that may name this row of the table it sits in, so that the table has to be looked up.
    public static bool MayNeedTable(string formula) => formula.Contains("[@", StringComparison.Ordinal);

    // [@], [@Column], [@[A]:[B]] and Table[@Column] as [#This Row] forms behind the table's name; null when it stays as it is.
    private static StructuredReferenceNode? ThisRow(StructuredReferenceNode reference, string? table)
    {
        string specifier = reference.Specifier;
        if ((reference.Table ?? table) is not { Length: > 0 } name || !specifier.StartsWith("[@", StringComparison.Ordinal))
        {
            return null;
        }

        string column = specifier[2..^1].Trim();
        if (column.StartsWith('#'))
        {
            return null;
        }

        string stored = column.Length == 0 ? "[#This Row]" : column.StartsWith('[') ? "[[#This Row]," + column + "]" : "[[#This Row],[" + column + "]]";
        return new StructuredReferenceNode(reference.Prefix, name, stored);
    }

    // A newer function typed without its prefix, or one that is handed a function by name. Null when the call stays as it is.
    private static FunctionCallNode? Call(FunctionCallNode call, HashSet<string> bound)
    {
        bool newer = !call.NameIsFileForm && FutureFunctions.PrefixFor(call.Name).Length != 0 && !bound.Contains(call.Name);
        FormulaNode[]? args = null;
        int slot = FunctionSlot(call.Name, call.Arguments.Count);
        if (slot >= 0 && slot < call.Arguments.Count && ByName(call.Arguments[slot], bound) is { } named)
        {
            args = [.. call.Arguments];
            args[slot] = named;
        }

        if (!newer && args is null)
        {
            return null;
        }

        // With NameIsFileForm false the printer adds the prefix, and _xlpm. to the names a LET or LAMBDA binds.
        return new FunctionCallNode(newer ? call.Name.ToUpperInvariant() : call.RawName, args ?? call.ArgumentArray)
        {
            InnerSpace = call.InnerSpace,
            NameIsFileForm = !newer && call.NameIsFileForm,
        };
    }

    // The arguments of a call as a file holds them, where one of them is a built-in function passed by its name. For the binary
    // formats, which write tokens and not text.
    public static FormulaNode[] NamedFunctions(string function, FormulaNode[] arguments, IEnumerable<string> bound)
    {
        int slot = FunctionSlot(function, arguments.Length);
        if (slot < 0 || slot >= arguments.Length || ByName(arguments[slot], new HashSet<string>(bound, StringComparer.OrdinalIgnoreCase)) is not { } named)
        {
            return arguments;
        }

        FormulaNode[] args = [.. arguments];
        args[slot] = named;
        return args;
    }

    // The argument of these functions that takes a function, or -1.
    private static int FunctionSlot(string function, int count) => function.ToUpperInvariant() switch
    {
        "BYROW" or "BYCOL" => 1,
        "GROUPBY" or "REDUCE" or "SCAN" or "MAKEARRAY" => 2,
        "PIVOTBY" => 3,
        "MAP" => count - 1,
        _ => -1,
    };

    // SUM in GROUPBY(a, b, SUM) or in HSTACK(SUM, MAX) there; null when nothing in the argument is a built-in function named by itself.
    private static FormulaNode? ByName(FormulaNode argument, HashSet<string> bound)
    {
        Nesting.Check();
        if (argument is NameNode { Prefix: null } name && !name.Name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase) && !bound.Contains(name.Name)
            && Templating.TemplateSyntax.DefaultRegistry.TryGet(name.Name, out FunctionDefinition? function) && function is { Eager: not null })
        {
            var replaced = new NameNode(null, "_xleta." + name.Name.ToUpperInvariant()) { LeadingSpace = name.LeadingSpace, TrailingSpace = name.TrailingSpace };
            return replaced;
        }

        if (argument is FunctionCallNode stack && stack.Name.ToUpperInvariant() is "HSTACK" or "VSTACK")
        {
            FormulaNode[] args = [.. stack.Arguments];
            bool any = false;
            for (int i = 0; i < args.Length; i++)
            {
                if (ByName(args[i], bound) is { } named)
                {
                    args[i] = named;
                    any = true;
                }
            }

            if (any)
            {
                return new FunctionCallNode(stack.RawName, args)
                {
                    InnerSpace = stack.InnerSpace,
                    NameIsFileForm = stack.NameIsFileForm,
                    LeadingSpace = stack.LeadingSpace,
                    TrailingSpace = stack.TrailingSpace,
                };
            }
        }

        return null;
    }

    private static void CollectBoundNames(FormulaNode node, HashSet<string> bound)
    {
        Nesting.Check();
        if (node is FunctionCallNode call)
        {
            bool let = call.Name.Equals("LET", StringComparison.OrdinalIgnoreCase);
            if (let || call.Name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase))
            {
                for (int i = 0; i < call.Arguments.Count - 1; i += let ? 2 : 1)
                {
                    if (call.Arguments[i] is NameNode name)
                    {
                        bound.Add(name.BareName);
                    }
                }
            }
        }

        foreach (FormulaNode child in node.Children)
        {
            CollectBoundNames(child, bound);
        }
    }

    // Bounds: every index into text is checked against its length, and no more than MaxName characters before a mark are copied.
    private static bool Scan<T>(ReadOnlySpan<T> text, SearchValues<T> marks)
        where T : unmanaged, IBinaryInteger<T>
    {
        Span<char> name = stackalloc char[MaxName];
        int from = 0;
        while (from < text.Length)
        {
            int at = text[from..].IndexOfAny(marks);
            if (at < 0)
            {
                break;
            }

            at += from;
            from = at + 1;
            char before = at > 0 ? (char)int.CreateTruncating(text[at - 1]) : '\0';
            switch ((char)int.CreateTruncating(text[at]))
            {
                case '@':
                case '#' when char.IsAsciiLetterOrDigit(before) || before is ')' or ']' or '_':
                case ':' when before == '.' || (at + 1 < text.Length && int.CreateTruncating(text[at + 1]) == '.'):
                    return true;
                case '(':
                    int n = 0;
                    while (n < MaxName && at - n > 0 && (char)int.CreateTruncating(text[at - n - 1]) is var c && (char.IsAsciiLetterOrDigit(c) || c is '.' or '_'))
                    {
                        name[MaxName - ++n] = c;
                    }

                    if (n > 0 && NamesAChange(name[(MaxName - n)..]))
                    {
                        return true;
                    }

                    break;
            }
        }

        return false;
    }

    // A newer function without prefix, or (with or without one) a function that may be handed another by name.
    private static bool NamesAChange(ReadOnlySpan<char> name)
    {
        bool prefixed = name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase);
        if (!prefixed)
        {
            if (FutureFunctions.IsNewer(name))
            {
                return true;
            }
        }
        else
        {
            name = name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ? name[6..] : name;
        }

        return name.Length is >= 3 and <= 9 && (name.Equals("GROUPBY", StringComparison.OrdinalIgnoreCase) || name.Equals("PIVOTBY", StringComparison.OrdinalIgnoreCase)
            || name.Equals("BYROW", StringComparison.OrdinalIgnoreCase) || name.Equals("BYCOL", StringComparison.OrdinalIgnoreCase)
            || name.Equals("REDUCE", StringComparison.OrdinalIgnoreCase) || name.Equals("SCAN", StringComparison.OrdinalIgnoreCase)
            || name.Equals("MAKEARRAY", StringComparison.OrdinalIgnoreCase) || name.Equals("MAP", StringComparison.OrdinalIgnoreCase));
    }
}
