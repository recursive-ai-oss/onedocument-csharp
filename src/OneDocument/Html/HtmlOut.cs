using System.Text;

namespace RecursiveAI.OneDocument;

/// <summary>
/// How a string from a document is turned into markup by the HTML and SVG writers. Each method is for one place a value can land. All of them drop
/// control characters that may not be written and the two noncharacters XML forbids, and write U+FFFD for a surrogate without its pair. A string
/// that needs nothing comes back as it is.
/// </summary>
internal static class HtmlOut
{
    /// <summary>Element text, including the raw-text-like <c>title</c> element: <c>&amp; &lt; &gt;</c> become character references. Not for <c>style</c> or <c>script</c>.</summary>
    public static string Text(string value) => Encode(value, quotes: false);

    /// <summary>The inside of a double-quoted attribute: as <see cref="Text"/>, and <c>"</c> becomes <c>&amp;quot;</c>.</summary>
    public static string Attribute(string value) => Encode(value, quotes: true);

    /// <summary>
    /// A quoted CSS string, delimiters included. Anything that could end the string, a declaration or a <c>style</c> element is written as a CSS
    /// escape, because the element is read as raw text where character references mean nothing. With <paramref name="quote"/> <c>'</c> the result
    /// also holds no <c>"</c> or <c>&amp;</c>, so it goes into a double-quoted attribute unchanged.
    /// </summary>
    public static string CssString(string value, char quote = '"')
    {
        var sb = new StringBuilder(value.Length + 2);
        sb.Append(quote);
        for (int i = 0; i < value.Length; i++)
        {
            char c = value[i];
            if (char.IsControl(c) || c is '\uFFFE' or '\uFFFF')
            {
                continue;
            }

            if (char.IsSurrogate(c) && !IsPaired(value, i))
            {
                sb.Append('\uFFFD');
            }
            else if (c is '"' or '\\' or '<' or '>' or ';' || (quote == '\'' && c is '\'' or '&'))
            {
                // The space ends the escape; CSS takes it as part of it.
                sb.Append('\\').Append(((int)c).ToString("x", System.Globalization.CultureInfo.InvariantCulture)).Append(' ');
            }
            else
            {
                sb.Append(c);
            }
        }

        return sb.Append(quote).ToString();
    }

    private static bool IsPaired(string value, int i) => char.IsHighSurrogate(value[i])
        ? i + 1 < value.Length && char.IsLowSurrogate(value[i + 1])
        : i > 0 && char.IsHighSurrogate(value[i - 1]);

    private static string Encode(string value, bool quotes)
    {
        StringBuilder? sb = null;
        for (int i = 0; i < value.Length; i++)
        {
            char c = value[i];
            string? replacement = c switch
            {
                '&' => "&amp;",
                '<' => "&lt;",
                '>' => "&gt;",
                '"' when quotes => "&quot;",
                < ' ' when c is not ('\t' or '\n' or '\r') => string.Empty,
                '\uFFFE' or '\uFFFF' => string.Empty,
                _ when char.IsSurrogate(c) && !IsPaired(value, i) => "\uFFFD",
                _ => null,
            };

            if (replacement is not null)
            {
                sb ??= new StringBuilder(value, 0, i, value.Length + 16);
                sb.Append(replacement);
            }
            else
            {
                sb?.Append(c);
            }
        }

        return sb?.ToString() ?? value;
    }
}
