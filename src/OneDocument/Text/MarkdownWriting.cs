using System.Text;

namespace RecursiveAI.OneDocument.TextExtraction;

/// <summary>What every Markdown writer in the family shares: escaping text so it reads back as itself, and the pipe table.</summary>
internal static class MarkdownWriting
{
    private static readonly System.Buffers.SearchValues<char> s_entityChars = System.Buffers.SearchValues.Create("#abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789");

    /// <summary>Escapes what Markdown would read as markup: the characters that start emphasis, links, code or tags, and the starts of lines that read as block markers.</summary>
    public static string EscapeText(string text, bool inTable, bool lineStart)
    {
        var sb = new StringBuilder(text.Length + 8);
        int i = 0;
        if (lineStart)
        {
            // Block markers at the start of a line: #, bullet and number markers, setext underlines and indented code.
            while (i < text.Length && text[i] is ' ' or '\t')
            {
                i++;
            }

            if (i < text.Length)
            {
                char c = text[i];
                if (c == '#' || ((c is '-' or '+') && (i + 1 >= text.Length || text[i + 1] is ' ' or '-' or '+')) || (c == '=' && text.AsSpan(i).IndexOfAnyExcept('=') < 0))
                {
                    sb.Append('\\');
                }
                else if (char.IsAsciiDigit(c))
                {
                    int j = i;
                    while (j < text.Length && char.IsAsciiDigit(text[j]))
                    {
                        j++;
                    }

                    if (j < text.Length && text[j] is '.' or ')' && j - i <= 9)
                    {
                        sb.Append(text, i, j - i).Append('\\');
                        i = j;
                    }
                }
            }
        }

        for (; i < text.Length; i++)
        {
            char c = text[i];
            switch (c)
            {
                case '\\' or '`' or '*' or '[' or ']' or '<' or '>' or '~':
                    sb.Append('\\').Append(c);
                    break;
                case '|':
                    sb.Append(inTable ? "\\|" : "|");
                    break;
                case '_':
                    {
                        bool prevWord = i > 0 && char.IsLetterOrDigit(text[i - 1]);
                        bool nextWord = i + 1 < text.Length && char.IsLetterOrDigit(text[i + 1]);
                        sb.Append(prevWord && nextWord ? "_" : "\\_");
                        break;
                    }

                case '&':
                    {
                        int semi = text.IndexOf(';', i);
                        bool entity = semi > i + 1 && semi - i <= 33 && text.AsSpan(i + 1, semi - i - 1).IndexOfAnyExcept(s_entityChars) < 0;
                        sb.Append(entity ? "\\&" : "&");
                        break;
                    }

                case '\t':
                    sb.Append(' ');
                    break;
                case '\n' or '\r':
                    sb.Append(' ');
                    break;
                default:
                    sb.Append(c);
                    break;
            }
        }

        return sb.ToString();
    }

    /// <summary>
    /// Keeps text from reading as a formula in readers that take TeX math. Where finished inline Markdown holds two or more <c>$</c> (in text, code or an
    /// address), every <c>$</c> outside code spans, autolinks and link destinations is written <c>\$</c>: a lone <c>$</c> has nothing to pair with and is
    /// left as it is. A <c>\(</c> with a <c>\)</c> after it is written <c>&amp;#40;</c>. Both read the same without math. The argument is one block or
    /// table cell, and this runs before <see cref="GuardAutolinks"/>, which has to see the backslashes.
    /// </summary>
    public static string GuardMath(string markdown)
    {
        bool dollars = markdown.AsSpan().Count('$') > 1;
        if (!dollars && !(markdown.Contains("\\(", StringComparison.Ordinal) && markdown.Contains("\\)", StringComparison.Ordinal)))
        {
            return markdown;
        }

        var sb = new StringBuilder(markdown.Length + 8);
        for (int i = 0; i < markdown.Length; i++)
        {
            int end = i;
            char c = markdown[i];
            if (c == '\\')
            {
                if (i + 1 < markdown.Length && markdown[i + 1] == '(' && markdown.IndexOf("\\)", i + 2, StringComparison.Ordinal) >= 0)
                {
                    sb.Append("&#40;");
                    i++;
                    continue;
                }

                end = Math.Min(i + 1, markdown.Length - 1);
            }
            else if (c == '`')
            {
                int run = 1;
                while (i + run < markdown.Length && markdown[i + run] == '`')
                {
                    run++;
                }

                int close = ClosingRun(markdown, i + run, run);
                end = (close < 0 ? i : close) + run - 1;
            }
            else if (c == '<' || (c == ']' && i + 1 < markdown.Length && markdown[i + 1] == '('))
            {
                // No escape works inside an autolink, so one that ends in a backslash still ends at its ">".
                int from = i + 2;
                if (c == ']' && from < markdown.Length && markdown[from] == '<')
                {
                    from = Unescaped(markdown, from + 1, '>') + 1;
                }

                int close = c == '<' ? markdown.IndexOf('>', i + 1) : Unescaped(markdown, from, ')');
                end = close < 0 ? markdown.Length - 1 : close;
            }
            else if (c == '$' && dollars)
            {
                sb.Append('\\');
            }

            sb.Append(markdown, i, end - i + 1);
            i = end;
        }

        return sb.ToString();
    }

    /// <summary>
    /// A reader with TeX math takes a line that starts with <c>\[</c>, up to the next <c>\]</c> wherever it is, as a displayed formula, across
    /// paragraphs and code blocks. An escaped bracket of the text that starts a line with a <c>\]</c> after it is written <c>&amp;#91;</c> instead. The
    /// argument is the finished Markdown.
    /// </summary>
    public static string GuardDisplayMath(string markdown)
    {
        if (!markdown.Contains("\\[", StringComparison.Ordinal) || !markdown.Contains("\\]", StringComparison.Ordinal))
        {
            return markdown;
        }

        string[] lines = markdown.Split('\n');
        int lastClosing = Array.FindLastIndex(lines, static l => l.Contains("\\]", StringComparison.Ordinal));

        // The fences written here are backticks alone, indented at most; a line of text never is, because its backticks are escaped.
        string? fence = null;
        for (int i = 0; i <= lastClosing; i++)
        {
            ReadOnlySpan<char> line = lines[i].AsSpan().TrimStart(' ');
            if (fence is not null)
            {
                fence = line.SequenceEqual(fence) ? null : fence;
            }
            else if (line.Length >= 3 && !line.ContainsAnyExcept('`'))
            {
                fence = line.ToString();
            }
            else
            {
                int at = ContentStart(lines[i]);
                if (lines[i].AsSpan(at).StartsWith("\\[") && (i < lastClosing || lines[i].IndexOf("\\]", at + 2, StringComparison.Ordinal) >= 0))
                {
                    lines[i] = string.Concat(lines[i].AsSpan(0, at), "&#91;", lines[i].AsSpan(at + 2));
                }
            }
        }

        return string.Join('\n', lines);
    }

    // Where the text of a line begins, after indentation, quote markers, list markers and a footnote label.
    private static int ContentStart(string line)
    {
        int i = 0;
        while (i < line.Length)
        {
            if (char.IsWhiteSpace(line[i]) || line[i] == '>')
            {
                i++;
                continue;
            }

            int end = i;
            if (line[i] is '-' or '*' or '+')
            {
                end = i + 1;
            }
            else if (char.IsAsciiDigit(line[i]))
            {
                while (end < line.Length && char.IsAsciiDigit(line[end]))
                {
                    end++;
                }

                end = end < line.Length && line[end] is '.' or ')' ? end + 1 : i;
            }
            else if (line.AsSpan(i).StartsWith("[^"))
            {
                int close = line.IndexOf("]:", i + 2, StringComparison.Ordinal);
                end = close < 0 ? i : close + 2;
            }

            if (end == i || end >= line.Length || line[end] is not (' ' or '\t'))
            {
                break;
            }

            i = end;
        }

        return i;
    }

    /// <summary>
    /// GFM turns a bare <c>http://</c>, <c>https://</c>, <c>ftp://</c> or <c>www.</c> in text into a link that runs to the next space or <c>&lt;</c>,
    /// taking with it the backslash of a following escape, the backtick that opens a code span or the bracket that opens a link, so that what they held back is read as Markdown.
    /// Where the run that follows such a start holds one of them, the start is escaped, which a reader shows unchanged but does not link. Code spans,
    /// link destinations and <c>&lt;...&gt;</c> are left alone. The argument is finished inline Markdown.
    /// </summary>
    public static string GuardAutolinks(string markdown)
    {
        StringBuilder? sb = null;
        int copied = 0;
        for (int i = 0; i < markdown.Length; i++)
        {
            char c = markdown[i];
            if (c == '\\')
            {
                i++;
            }
            else if (c == '`')
            {
                int run = 1;
                while (i + run < markdown.Length && markdown[i + run] == '`')
                {
                    run++;
                }

                int close = ClosingRun(markdown, i + run, run);
                i = (close < 0 ? i : close) + run - 1;
            }
            else if (c == '<' || (c == ']' && i + 1 < markdown.Length && markdown[i + 1] == '('))
            {
                char end = c == '<' ? '>' : ')';
                int j = i + 1;
                if (c == ']' && j + 1 < markdown.Length && markdown[j + 1] == '<')
                {
                    j = Unescaped(markdown, j + 2, '>');
                }

                // No escape works inside an autolink, so one that ends in a backslash still ends at its ">".
                int closing = c == '<' ? markdown.IndexOf('>', i + 1) : Unescaped(markdown, j, end);
                i = closing < 0 ? markdown.Length - 1 : closing;
            }
            else
            {
                int at = -1;
                if (c == ':' && string.CompareOrdinal(markdown, i + 1, "//", 0, 2) == 0
                    && (EndsWith(markdown, i, "http") || EndsWith(markdown, i, "https") || EndsWith(markdown, i, "ftp")))
                {
                    at = i;
                }
                else if (c is 'w' or 'W' && markdown.AsSpan(i).StartsWith("www.", StringComparison.OrdinalIgnoreCase))
                {
                    at = i + 3;
                }

                if (at >= 0 && RunsIntoSyntax(markdown, at))
                {
                    sb ??= new StringBuilder(markdown.Length + 8);
                    sb.Append(markdown, copied, at - copied).Append('\\');
                    copied = at;
                    i = at;
                }
            }
        }

        return sb is null ? markdown : sb.Append(markdown, copied, markdown.Length - copied).ToString();
    }

    private static bool EndsWith(string text, int end, string word) =>
        end >= word.Length && text.AsSpan(end - word.Length, word.Length).Equals(word, StringComparison.OrdinalIgnoreCase);

    private static bool RunsIntoSyntax(string text, int from)
    {
        for (int i = from; i < text.Length && text[i] is not (' ' or '\t' or '\n' or '\r' or '\v' or '\f' or '<'); i++)
        {
            // A backslash that ends the line is a hard break, which holds nothing back.
            if (text[i] is '`' or '[' || (text[i] == '\\' && i + 1 < text.Length && text[i + 1] is not ('\n' or '\r')))
            {
                return true;
            }
        }

        return false;
    }

    private static int ClosingRun(string text, int from, int length)
    {
        for (int i = text.IndexOf('`', from); i >= 0; i = text.IndexOf('`', i))
        {
            int start = i;
            while (i < text.Length && text[i] == '`')
            {
                i++;
            }

            if (i - start == length)
            {
                return start;
            }
        }

        return -1;
    }

    private static int Unescaped(string text, int from, char wanted)
    {
        for (int i = from; i < text.Length; i++)
        {
            if (text[i] == '\\')
            {
                i++;
            }
            else if (text[i] == wanted)
            {
                return i;
            }
        }

        return text.Length;
    }

    /// <summary>Writes a GitHub Flavored Markdown pipe table. The first row is the header. Cells must already be escaped and free of line ends.</summary>
    /// <param name="sb">Where the table goes; every line ends with a line feed.</param>
    /// <param name="rows">The rows, all of the same length, the header first.</param>
    /// <param name="alignments">Per column: 0 none, 1 left, 2 centre, 3 right.</param>
    public static void WriteTable(StringBuilder sb, IReadOnlyList<List<string>> rows, IReadOnlyList<int> alignments)
    {
        void Row(List<string> cells)
        {
            sb.Append('|');
            foreach (string c in cells)
            {
                sb.Append(' ').Append(c.Length == 0 ? " " : c).Append(" |");
            }

            sb.Append('\n');
        }

        Row(rows[0]);
        sb.Append('|');
        foreach (int a in alignments)
        {
            sb.Append(a switch { 1 => " :--- |", 2 => " :---: |", 3 => " ---: |", _ => " --- |" });
        }

        sb.Append('\n');
        for (int r = 1; r < rows.Count; r++)
        {
            Row(rows[r]);
        }
    }
}
