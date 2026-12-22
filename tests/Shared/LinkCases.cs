namespace RecursiveAI.OneDocument.Tests.Links;

/// <summary>Addresses a document might carry, for the writers of HTML, Markdown and SVG.</summary>
internal static class LinkCases
{
    /// <summary>Never written as a link.</summary>
    public static readonly string[] Refused =
    [
        "javascript:alert(1)", "JaVaScRiPt:alert(1)", "  javascript:alert(1)  ", "\tjavascript:alert(1)", "java\tscript:alert(1)", "java\nscript:alert(1)",
        "java\r\nscript:alert(1)", "vbscript:msgbox(1)", "data:text/html,<script>alert(1)</script>", "data:image/png;base64,AAAA", "java%73cript:alert(1)",
        "%6Aavascript:alert(1)", "foo:bar", "ftps://a.example/f", "sms:123", "blob:x", "C:\\temp\\a.txt", ":alert(1)",
        "/\\evil.example", "\\/evil.example", "/\t\\evil.example",
        "java\u2028script:alert(1)", "\u2028javascript:alert(1)", "javascript\u2029:alert(1)", "javascript\u0085:alert(1)", "java\u007Fscript:alert(1)",
        "httpſ://a.example/", "ｊavascript:alert(1)",
    ];

    /// <summary>Kept, and written exactly as they are.</summary>
    public static readonly string[] Kept =
    [
        "http://a.example/p?q=1&r=2#f", "HTTPS://A.example/", "mailto:a@example.com", "tel:+15551234", "ftp://a.example/f", "page.html",
        "../up/page.html", "#frag", "?q=1", "/abs/path", "a/b:c",
        "//host.example/share/a.docx", "\\\\host.example\\share\\a (1).docx", "file:///C:/dir/a.docx", "file:\\\\\\host.example\\share\\a.docx",
    ];

    /// <summary>Character references the input format did not decode: text, not a scheme. Whatever is written must stay inert.</summary>
    public static readonly string[] Literal =
    [
        "&#106;avascript:alert(1)", "&#x6A;avascript:alert(1)", "javascript&colon;alert(1)", "javascript&#58;alert(1)", "java&Tab;script&colon;alert(1)",
        "a`<img src=x onerror=alert(1)>`", "x) [y](javascript:alert(1)",
    ];
}
