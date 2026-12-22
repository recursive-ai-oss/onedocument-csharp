using System.Text.RegularExpressions;
using OneHtmlDocument = RecursiveAI.OneHtml.Document;
using RecursiveAI.OneHtml;

namespace RecursiveAI.OneDocument.Tests.Links;

/// <summary>Parses written HTML as a browser does and looks at every address and element in it. Kept apart from the library's own rule.</summary>
internal static partial class LinkChecks
{
    private static readonly string[] Navigation = ["href", "xlink:href", "action", "formaction", "cite", "longdesc"];
    private static readonly string[] Fetched = ["src", "srcset", "poster", "background", "data"];
    private static readonly string[] Active = ["script", "iframe", "object", "embed", "svg", "base", "form", "link"];

    public static void Safe(string html, bool file = true)
    {
        var page = OneHtmlDocument.Parse(html);
        foreach (var e in page.DocumentElement!.QuerySelectorAll("*").Prepend(page.DocumentElement!))
        {
            Assert.DoesNotContain(e.LocalName, Active);
            foreach (string name in Navigation)
            {
                if (e.GetAttribute(name) is { } v)
                {
                    Assert.True(Allowed(v, file ? "http|https|mailto|tel|ftp|file" : "http|https|mailto|tel|ftp", networkPaths: true), e.LocalName + " " + name + "=" + v);
                }
            }

            foreach (string name in Fetched)
            {
                if (e.GetAttribute(name) is { } v)
                {
                    Assert.True(Allowed(v, "http|https|cid", networkPaths: false) || Image().IsMatch(v), e.LocalName + " " + name + "=" + v);
                }
            }

            foreach (string attribute in new[] { "onerror", "onclick", "onload", "onmouseover" })
            {
                Assert.Null(e.GetAttribute(attribute));
            }

            string css = (e.GetAttribute("style") ?? string.Empty) + (e.LocalName == "style" ? e.TextContent : string.Empty);
            // url( inside a quoted string is text.
            Assert.DoesNotMatch(Url(), Quoted().Replace(css, "\"\""));
        }
    }

    private static bool Allowed(string value, string schemes, bool networkPaths)
    {
        string v = value.Trim([.. Enumerable.Range(0, 33).Select(static i => (char)i)]).Replace("\t", "").Replace("\n", "").Replace("\r", "");
        if (v.Length >= 2 && v[0] is '/' or '\\' && v[1] is '/' or '\\' && !(networkPaths && v[0] == v[1]))
        {
            return false;
        }

        Match m = Scheme().Match(v);
        return !m.Success || Regex.IsMatch(m.Groups[1].Value, "^(" + schemes + ")$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    [GeneratedRegex("^([a-zA-Z][a-zA-Z0-9+.-]*):")]
    private static partial Regex Scheme();

    [GeneratedRegex("^data:image/(png|jpeg|gif|bmp|webp);")]
    private static partial Regex Image();

    [GeneratedRegex("\"(\\\\[^\n]|[^\"\\\\\n])*\"|'(\\\\[^\n]|[^'\\\\\n])*'")]
    private static partial Regex Quoted();

    [GeneratedRegex(@"url\s*\(", RegexOptions.IgnoreCase)]
    private static partial Regex Url();
}
