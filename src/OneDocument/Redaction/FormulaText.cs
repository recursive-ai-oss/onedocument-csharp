using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Calc;

namespace RecursiveAI.OneDocument.Redaction;

// A formula as tokens, so that what is removed leaves a formula behind (ECMA-376 Part 1 §18.17): a number goes whole, text stays
// inside its quotes or brackets, and references, built-in functions, error values and operators are not rewritten.
internal static class FormulaText
{
    private enum Kind
    {
        // The format's own: references, built-in function names, TRUE and FALSE, error values, table item specifiers.
        Syntax,
        Operator,
        Number,

        // A name its author gave: a defined name, a sheet, a table or a function of their own.
        Name,

        // The inside of a string constant, a quoted sheet name or a column name of a structured reference.
        Text,
        QuotedName,
        Column,
    }

    private readonly record struct Token(Kind Kind, int Start, int End, bool InArray = false);

    private static readonly string[] Errors =
    [
        "#GETTING_DATA", "#DIV/0!", "#VALUE!", "#SPILL!", "#BLOCKED!", "#CONNECT!", "#UNKNOWN!", "#FIELD!", "#EXTERNAL!", "#PYTHON!",
        "#NAME?", "#NULL!", "#CALC!", "#BUSY!", "#NUM!", "#REF!", "#N/A",
    ];

    private static readonly string[] Specifiers = ["#This Row", "#Headers", "#Totals", "#Data", "#All"];

    private static readonly Lazy<FunctionRegistry> Functions = new(FunctionRegistry.CreateDefault);

    // The characters that are the format's own, which the search for survivors passes over.
    public static bool[] Syntax(string formula)
    {
        var syntax = new bool[formula.Length];
        foreach (Token t in Tokens(formula))
        {
            if (t.Kind == Kind.Syntax)
            {
                syntax.AsSpan(t.Start, t.End - t.Start).Fill(true);
            }
        }

        return syntax;
    }

    // Removes the matches from a formula. Returns the number of replacements.
    public static int Redact(string formula, RedactionContext ctx, string location, out string result)
    {
        result = formula;
        var spans = new List<(int Start, int Length)>();
        var covered = new bool[formula.Length];
        if (ctx.FindSpans(formula, location, spans))
        {
            foreach ((int s, int l) in spans)
            {
                covered.AsSpan(s, l).Fill(true);
            }
        }

        List<Token> tokens = Tokens(formula);
        foreach (Token t in tokens)
        {
            // Quoted text is also matched as it reads, without its doubled quotes or escapes.
            if (t.Kind is Kind.Text or Kind.QuotedName or Kind.Column)
            {
                string read = Read(formula, t.Kind, t.Start, t.End, out List<int> places);
                if (ctx.FindSpans(read, location, spans))
                {
                    foreach ((int s, int l) in spans)
                    {
                        int from = places[s];
                        int to = s + l < places.Count ? places[s + l] : t.End;
                        covered.AsSpan(from, to - from).Fill(true);
                    }
                }
            }
        }

        var sb = new StringBuilder(formula.Length);
        int at = 0;
        int count = 0;
        foreach (Token t in tokens)
        {
            if (t.Kind is Kind.Syntax or Kind.Operator || !covered.AsSpan(t.Start, t.End - t.Start).Contains(true))
            {
                continue;
            }

            if (t.Kind == Kind.Number)
            {
                // No part of a number can stay. A name stands where the number did; an array constant takes only constants.
                string mark = ctx.Mark(formula[t.Start..t.End], identifier: true);
                sb.Append(formula, at, t.Start - at).Append(t.InArray ? "\"" + mark + "\"" : mark);
                at = t.End;
                count++;
                continue;
            }

            for (int i = t.Start; i < t.End;)
            {
                if (!covered[i])
                {
                    i++;
                    continue;
                }

                int end = i;
                while (end < t.End && covered[end])
                {
                    end++;
                }

                sb.Append(formula, at, i - at).Append(ctx.Mark(Read(formula, t.Kind, i, end, out _), identifier: true));
                at = i = end;
                count++;
            }
        }

        if (count > 0)
        {
            result = sb.Append(formula, at, formula.Length - at).ToString();
        }

        return count;
    }

    private static string Read(string formula, Kind kind, int start, int end, out List<int> places)
    {
        var sb = new StringBuilder(end - start);
        places = new List<int>(end - start);
        for (int i = start; i < end; i++)
        {
            places.Add(i);
            bool escape = kind switch
            {
                Kind.Text => formula[i] == '"',
                Kind.QuotedName => formula[i] == '\'',
                Kind.Column => formula[i] == '\'',
                _ => false,
            };
            if (escape && i + 1 < end)
            {
                i++;
            }

            sb.Append(formula[i]);
        }

        return sb.ToString();
    }

    private static List<Token> Tokens(string formula)
    {
        var tokens = new List<Token>();
        int braces = 0;
        int i = 0;
        while (i < formula.Length)
        {
            char c = formula[i];
            if (c is '"' or '\'')
            {
                int close = Close(formula, i, c);
                int from = i + 1;
                if (c == '\'' && formula.LastIndexOf(']', close - 1, close - from) is >= 0 and int book)
                {
                    tokens.Add(new Token(Kind.Syntax, formula.LastIndexOf('[', book, book - from + 1) is >= 0 and int open ? open : book, book + 1));
                    from = book + 1;
                }

                tokens.Add(new Token(c == '"' ? Kind.Text : Kind.QuotedName, from, close));
                i = close + 1;
            }
            else if (c == '[')
            {
                i = Bracket(formula, i, tokens);
            }
            else if (c == '#' && Array.Find(Errors, e => string.CompareOrdinal(formula, i, e, 0, e.Length) == 0) is { } error)
            {
                tokens.Add(new Token(Kind.Syntax, i, i + error.Length));
                i += error.Length;
            }
            else if (IsNumberStart(formula, i))
            {
                int end = NumberEnd(formula, i);
                bool rows = end < formula.Length && formula[end] == ':' || i > 0 && formula[i - 1] == ':';
                if (end < formula.Length && IsWord(formula[end]))
                {
                    i = Word(formula, i, tokens);
                    continue;
                }

                // 3:7 names rows.
                tokens.Add(new Token(rows && formula.AsSpan(i, end - i).IndexOfAnyExceptInRange('0', '9') < 0 ? Kind.Syntax : Kind.Number, i, end, braces > 0));
                i = end;
            }
            else if (IsWord(c))
            {
                i = Word(formula, i, tokens);
            }
            else
            {
                braces += c == '{' ? 1 : c == '}' ? -1 : 0;
                tokens.Add(new Token(Kind.Operator, i, i + 1));
                i++;
            }
        }

        return tokens;
    }

    private static bool IsWord(char c) => char.IsLetterOrDigit(c) || c is '_' or '.' or '$' or '\\' or '?';

    private static bool IsNumberStart(string f, int i) => char.IsAsciiDigit(f[i]) || f[i] == '.' && i + 1 < f.Length && char.IsAsciiDigit(f[i + 1]);

    private static int NumberEnd(string f, int i)
    {
        while (i < f.Length && (char.IsAsciiDigit(f[i]) || f[i] == '.'))
        {
            i++;
        }

        if (i + 1 < f.Length && f[i] is 'e' or 'E')
        {
            int digits = f[i + 1] is '+' or '-' ? i + 2 : i + 1;
            if (digits < f.Length && char.IsAsciiDigit(f[digits]))
            {
                i = digits;
                while (i < f.Length && char.IsAsciiDigit(f[i]))
                {
                    i++;
                }
            }
        }

        return i;
    }

    private static int Word(string formula, int start, List<Token> tokens)
    {
        int i = start;
        while (i < formula.Length && IsWord(formula[i]))
        {
            i++;
        }

        string word = formula[start..i];
        char next = i < formula.Length ? formula[i] : '\0';
        bool syntax;
        if (next == '(')
        {
            string function = word.Replace("_xlfn.", string.Empty, StringComparison.OrdinalIgnoreCase).Replace("_xlws.", string.Empty, StringComparison.OrdinalIgnoreCase);
            syntax = Functions.Value.TryGet(function, out _);
        }
        else
        {
            bool range = next == ':' || start > 0 && formula[start - 1] == ':';
            syntax = next is not ('!' or '[') && (word is "TRUE" or "FALSE"
                || FormatValues.Reference(word) && (range || word.Any(char.IsAsciiDigit) && word.Any(char.IsAsciiLetter)));
        }

        tokens.Add(new Token(syntax ? Kind.Syntax : Kind.Name, start, i));
        return i;
    }

    private static int Close(string formula, int open, char quote)
    {
        for (int i = open + 1; i < formula.Length; i++)
        {
            if (formula[i] == quote)
            {
                if (i + 1 < formula.Length && formula[i + 1] == quote)
                {
                    i++;
                    continue;
                }

                return i;
            }
        }

        return formula.Length;
    }

    // The number of another workbook ([1]Sheet!A1), or a structured reference (Table1[[#This Row],[Column]]).
    private static int Bracket(string formula, int open, List<Token> tokens)
    {
        int close = formula.IndexOf(']', open + 1);
        if (close > open + 1 && !formula.AsSpan(open + 1, close - open - 1).ContainsAnyExceptInRange('0', '9')
            && (open == 0 || !IsWord(formula[open - 1])))
        {
            tokens.Add(new Token(Kind.Syntax, open, close + 1));
            return close + 1;
        }

        int depth = 0;
        int i = open;
        while (i < formula.Length)
        {
            char c = formula[i];
            if (c is '[' or ']')
            {
                depth += c == '[' ? 1 : -1;
                tokens.Add(new Token(Kind.Operator, i, i + 1));
                i++;
                if (depth == 0)
                {
                    break;
                }
            }
            else if (c is ',' or ':' or '@' or ' ')
            {
                tokens.Add(new Token(Kind.Operator, i, i + 1));
                i++;
            }
            else if (c == '#' && Array.Find(Specifiers, s => string.Compare(formula, i, s, 0, s.Length, StringComparison.OrdinalIgnoreCase) == 0) is { } specifier)
            {
                tokens.Add(new Token(Kind.Syntax, i, i + specifier.Length));
                i += specifier.Length;
            }
            else
            {
                int end = i;
                while (end < formula.Length && formula[end] is not ('[' or ']'))
                {
                    end += formula[end] == '\'' ? 2 : 1;
                }

                end = Math.Min(end, formula.Length);
                tokens.Add(new Token(Kind.Column, i, end));
                i = end;
            }
        }

        return i;
    }
}
