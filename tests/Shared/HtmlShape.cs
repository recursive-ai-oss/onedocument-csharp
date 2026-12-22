using System.Globalization;
using System.Text;
using RecursiveAI.OneHtml;
using RecursiveAI.OneHtml.Css;
using OneHtmlDocument = RecursiveAI.OneHtml.Document;

namespace RecursiveAI.OneDocument.Tests.Markup;

/// <summary>
/// What a browser would make of written HTML: its elements, their attribute names and the CSS tokens of its style elements and attributes. Two
/// outputs that differ only in the values from the document have the same shape.
/// </summary>
internal static class HtmlShape
{
    /// <summary>Values that try to leave the place they are written. All are legal in XML.</summary>
    public static readonly string[] Hostile =
    [
        "</style><script>alert(1)</script>",
        "x</STYLE ><img src=x onerror=alert(1)>",
        "</script><!--",
        "--><![CDATA[x]]>",
        "</title></textarea><svg onload=alert(1)>",
        "a\"b'c",
        "\"><b onclick=alert(1)>",
        "'><b onclick=alert(1)>",
        "a\\",
        "a\\\"}body{color:red}",
        "x\n}body{background:url(//e.example/p)}",
        "x\r\n\";}@import url(//e.example/a.css);",
        "expression(alert(1));}*{x:url(javascript:alert(1))",
        "&quot;&lt;/style&gt;",
        "\t\u007F\u0085y",
        "@MS \u660E\u671D \U0001F600",
    ];

    /// <summary>What no XML input can carry: NUL, other C0 controls, a form feed, noncharacters and unpaired surrogates.</summary>
    public static readonly string[] HostileBeyondXml =
    [
        "x\0y</style><script>alert(1)</script>",
        "x\f}body{background:url(//e.example/p)}",
        "x\u0001\u001B\uFFFE\uFFFFy",
        "x\uD800</style>",
        "x\uDC00\"",
    ];

    public static string Attr(string v) => v.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;")
        .Replace("\t", "&#9;").Replace("\n", "&#10;").Replace("\r", "&#13;");

    /// <summary>A name as a CSS string must give it back: without the characters that are never written.</summary>
    public static string Written(string v)
    {
        var sb = new StringBuilder();
        foreach (Rune r in v.EnumerateRunes())
        {
            if (!Rune.IsControl(r) && r.Value is not (0xFFFE or 0xFFFF))
            {
                sb.Append(r.ToString());
            }
        }

        return sb.ToString();
    }

    public static string Of(string html) => Of(html, null);

    /// <summary>The shape; the decoded values of the CSS strings are added to <paramref name="strings"/>.</summary>
    public static string Of(string html, List<string>? strings)
    {
        Assert.DoesNotContain("<!--", html, StringComparison.Ordinal);
        Assert.DoesNotContain('\0', html);
        var page = OneHtmlDocument.Parse(html);
        var shape = new StringBuilder();
        foreach (var e in page.DocumentElement!.QuerySelectorAll("*").Prepend(page.DocumentElement!))
        {
            shape.Append('<').Append(e.LocalName);
            foreach (string name in Attributes)
            {
                if (e.GetAttribute(name) is not null)
                {
                    shape.Append(' ').Append(name);
                }
            }

            // Every attribute the element has is one of the known names.
            Assert.Equal(Attributes.Count(n => e.GetAttribute(n) is not null), AttributeCount(e));
            if (e.GetAttribute("style") is { } style)
            {
                Css(CssTree.ParseDeclarationList(style), shape, strings);
            }

            if (e.LocalName == "style")
            {
                Css(CssTree.ParseStylesheet(e.TextContent ?? string.Empty), shape, strings);
            }

            shape.Append(">\n");
        }

        return shape.ToString();
    }

    private static readonly string[] Attributes =
    [
        "alt", "aria-label", "charset", "class", "colspan", "content", "data-format", "data-rtf-attachment", "dir", "height", "hidden", "href", "id",
        "lang", "name", "role", "rowspan", "src", "start", "style", "type", "width",
    ];

    private static int AttributeCount(Node e) => e.Attributes.Count;

    private static void Css(CssTree tree, StringBuilder shape, List<string>? strings)
    {
        shape.Append(" {");
        for (int i = 0; i < tree.TokenCount; i++)
        {
            CssToken t = tree.GetToken(i);
            switch (t.Kind)
            {
                case CssTokenKind.Whitespace:
                    continue;
                case CssTokenKind.QuotedString:
                    Assert.True(t.IsTerminated, "an unterminated CSS string");
                    strings?.Add(t.Value.ToString());
                    shape.Append(" string");
                    continue;
                case CssTokenKind.BadString or CssTokenKind.BadUrl or CssTokenKind.Url or CssTokenKind.Function or CssTokenKind.Cdo or CssTokenKind.Cdc:
                    Assert.Fail("a CSS " + t.Kind + " token: " + t.Raw.ToString());
                    break;
                case CssTokenKind.AtKeyword:
                    Assert.Fail("a CSS at-rule: " + t.Raw.ToString());
                    break;
            }

            shape.Append(' ').Append(t.Raw);
        }

        shape.Append(string.Create(CultureInfo.InvariantCulture, $" }}{tree.CommentCount}"));
    }
}
