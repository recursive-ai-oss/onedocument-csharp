using System.Text;

namespace RecursiveAI.OneDocument;

/// <summary>
/// Which addresses taken from a document may be written into HTML, Markdown, SVG or a page link. A document's author chooses the address and the
/// output may be shown as it is, so only known schemes are written. An address is cleaned the way a browser's URL parser reads it (WHATWG URL) and the
/// cleaned string is the one to write, so that what was checked is what a browser sees. Character references must already be decoded; nothing is
/// percent-decoded, so an encoded scheme is an unknown one.
/// </summary>
internal static class SafeUrl
{
    /// <summary>
    /// A navigation target (<c>a href</c> and the like): <c>http</c>, <c>https</c>, <c>mailto</c>, <c>tel</c>, <c>ftp</c>, a reference
    /// without a scheme (relative, <c>#fragment</c>, <c>?query</c>, and the network paths <c>//host/...</c> and <c>\\host\share\...</c>, which Office
    /// documents use; not the mixed spellings <c>/\host</c> and <c>\/host</c>), and <c>file</c> when <paramref name="file"/> is true. It is false for the one
    /// writer that has always refused that scheme (HTML from a document), so that no writer links what it once would not. Returns the string to write,
    /// or null when there must be no link.
    /// </summary>
    public static string? Link(string url, bool file)
    {
        if (Clean(url) is not { } clean)
        {
            return null;
        }

        if (Scheme(clean) is not { } colon)
        {
            return StartsWithTwoSlashes(clean) && clean[0] != clean[1] ? null : clean;
        }

        // Ascii.EqualsIgnoreCase is false for any non-ASCII letter, so look-alike spellings do not match.
        ReadOnlySpan<char> scheme = clean.AsSpan(0, colon);
        return Ascii.EqualsIgnoreCase(scheme, "http") || Ascii.EqualsIgnoreCase(scheme, "https") || Ascii.EqualsIgnoreCase(scheme, "mailto")
            || Ascii.EqualsIgnoreCase(scheme, "tel") || Ascii.EqualsIgnoreCase(scheme, "ftp") || (file && Ascii.EqualsIgnoreCase(scheme, "file"))
            ? clean
            : null;
    }

    /// <summary>
    /// An address that is fetched without a click (<c>img src</c>, CSS <c>url()</c> and the like): <c>http</c>, <c>https</c>, a <c>data:</c> address
    /// of an image type other than SVG, or a reference without a scheme that does not start with two slashes of either kind (which names another host
    /// and, from a local page on Windows, a file share). Returns the string to write, or null when it must be left out.
    /// </summary>
    public static string? Resource(string url)
    {
        if (Clean(url) is not { } clean)
        {
            return null;
        }

        if (Scheme(clean) is not { } colon)
        {
            return StartsWithTwoSlashes(clean) ? null : clean;
        }

        ReadOnlySpan<char> scheme = clean.AsSpan(0, colon);
        if (Ascii.EqualsIgnoreCase(scheme, "http") || Ascii.EqualsIgnoreCase(scheme, "https"))
        {
            return clean;
        }

        return Ascii.EqualsIgnoreCase(scheme, "data") && IsImageData(clean.AsSpan(colon + 1)) ? clean : null;
    }

    // What follows "data:": "image/<subtype>", then parameters or the data. SVG is a document that can hold script, so it is not an image here.
    private static bool IsImageData(ReadOnlySpan<char> rest)
    {
        if (rest.Length < 6 || !Ascii.EqualsIgnoreCase(rest[..6], "image/"))
        {
            return false;
        }

        rest = rest[6..];
        int end = rest.IndexOfAny(';', ',');
        if (end <= 0 || !rest.Contains(','))
        {
            return false;
        }

        ReadOnlySpan<char> subtype = rest[..end];
        foreach (char c in subtype)
        {
            if (!(char.IsAsciiLetterOrDigit(c) || c is '.' or '+' or '-'))
            {
                return false;
            }
        }

        return !subtype.Contains("svg", StringComparison.OrdinalIgnoreCase);
    }

    private static bool StartsWithTwoSlashes(string url) => url.Length >= 2 && url[0] is '/' or '\\' && url[1] is '/' or '\\';

    // C0 controls and spaces are stripped from both ends and tab, LF and CR removed everywhere. Null when nothing is left, or when another control
    // character, a line separator or a surrogate without its pair remains (an output writer might drop it and so change what was checked).
    private static string? Clean(string url)
    {
        int start = 0;
        int end = url.Length;
        while (start < end && url[start] <= ' ')
        {
            start++;
        }

        while (end > start && url[end - 1] <= ' ')
        {
            end--;
        }

        var sb = new StringBuilder(end - start);
        for (int i = start; i < end; i++)
        {
            char c = url[i];
            if (c is '\t' or '\n' or '\r')
            {
                continue;
            }

            // A surrogate without its pair is dropped or replaced by whatever writes the address, which changes what was checked.
            bool paired = !char.IsSurrogate(c) || (char.IsHighSurrogate(c) ? i + 1 < end && char.IsLowSurrogate(url[i + 1]) : i > start && char.IsHighSurrogate(url[i - 1]));
            if (!paired || char.IsControl(c) || c is '\u2028' or '\u2029' or '\uFFFE' or '\uFFFF')
            {
                return null;
            }

            sb.Append(c);
        }

        return sb.Length == 0 ? null : sb.ToString();
    }

    // Where the scheme ends: the colon, when it comes before any of / \ ? #. Null for a reference without a scheme.
    private static int? Scheme(string url)
    {
        int delimiter = url.AsSpan().IndexOfAny(":/\\?#");
        return delimiter >= 0 && url[delimiter] == ':' ? delimiter : null;
    }
}
