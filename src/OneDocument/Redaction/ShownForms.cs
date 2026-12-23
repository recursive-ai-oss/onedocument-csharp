using System.Globalization;
using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Redaction;

// Characters a reader sees that are not stored as run text: symbols and the marks of mathematical objects.
internal static class ShownForms
{
    // A picture in a symbol font: it spells nothing, but it stands between its neighbours.
    private const string Picture = "\uFFFC";

    // Unicode's mapping of the Adobe Symbol encoding, letters A to Z and a to z.
    private const string SymbolCapitals = "\u0391\u0392\u03A7\u0394\u0395\u03A6\u0393\u0397\u0399\u03D1\u039A\u039B\u039C\u039D\u039F\u03A0\u0398\u03A1\u03A3\u03A4\u03A5\u03C2\u03A9\u039E\u03A8\u0396";
    private const string SymbolSmall = "\u03B1\u03B2\u03C7\u03B4\u03B5\u03C6\u03B3\u03B7\u03B9\u03D5\u03BA\u03BB\u03BC\u03BD\u03BF\u03C0\u03B8\u03C1\u03C3\u03C4\u03C5\u03D6\u03C9\u03BE\u03C8\u03B6";

    // What the text of a drawing run shows when its font is Symbol: the letters that font draws for the codes (ECMA-376 Part 1, run
    // fonts): latin is the font of the run's text, sym of its symbol characters, which are stored from U+F000). Null when the
    // stored text is what shows.
    public static string? DrawingText(MarkupNode text, string stored)
    {
        MarkupNode run = text.Parent;
        bool latin = false;
        bool symbol = false;
        for (MarkupNode p = run.IsNull ? default : run.FirstChild; !p.IsNull; p = p.NextSibling)
        {
            if (p.Kind != MarkupNodeKind.Element || p.LocalNameString != "rPr")
            {
                continue;
            }

            for (MarkupNode font = p.FirstChild; !font.IsNull; font = font.NextSibling)
            {
                // A Word run names its fonts in attributes of one element.
                if (font.Kind == MarkupNodeKind.Element && font.LocalNameString == "rFonts"
                    && (string.Equals(RedactionSupport.Attr(font, "ascii"), "Symbol", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(RedactionSupport.Attr(font, "hAnsi"), "Symbol", StringComparison.OrdinalIgnoreCase)))
                {
                    latin = symbol = true;
                }

                if (font.Kind == MarkupNodeKind.Element && string.Equals(RedactionSupport.Attr(font, "typeface"), "Symbol", StringComparison.OrdinalIgnoreCase))
                {
                    latin |= font.LocalNameString == "latin";
                    symbol = true;
                }
            }
        }

        if (!symbol)
        {
            return null;
        }

        var shown = new System.Text.StringBuilder(stored.Length);
        foreach (char c in stored)
        {
            bool stands = c is >= '\uF000' and <= '\uF0FF';
            int code = stands ? c - 0xF000 : c;
            shown.Append(!stands && !latin ? c.ToString()
                : code switch
                {
                    >= 'A' and <= 'Z' => SymbolCapitals.Substring(code - 'A', 1),
                    >= 'a' and <= 'z' => SymbolSmall.Substring(code - 'a', 1),
                    >= 0x20 and < 0x7F => ((char)code).ToString(),
                    _ => stands ? Picture : c.ToString(),
                });
        }

        string result = shown.ToString();
        return string.Equals(result, stored, StringComparison.Ordinal) ? null : result;
    }

    // What a w:sym or w16se:symEx shows, or null when the font does not say which character its code stands for.
    public static string? Symbol(MarkupNode symbol)
    {
        string font = (RedactionSupport.Attr(symbol, "font") ?? string.Empty).ToUpperInvariant();
        if (!int.TryParse(RedactionSupport.Attr(symbol, "char"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int code))
        {
            return null;
        }

        if (font is "WINGDINGS" or "WINGDINGS 2" or "WINGDINGS 3" or "WEBDINGS")
        {
            return Picture;
        }

        bool shifted = code is >= 0xF000 and <= 0xF0FF;
        if (font == "SYMBOL")
        {
            int c = shifted ? code - 0xF000 : code;
            return c switch
            {
                >= 'A' and <= 'Z' => SymbolCapitals.Substring(c - 'A', 1),
                >= 'a' and <= 'z' => SymbolSmall.Substring(c - 'a', 1),
                >= 0x20 and < 0x7F => ((char)c).ToString(),
                < 0x100 => Picture, // the upper half holds mathematical signs
                _ => null,
            };
        }

        return shifted || code is < 0x20 or > 0x10FFFF or (>= 0xD800 and <= 0xDFFF) ? null : char.ConvertFromUtf32(code);
    }
}
