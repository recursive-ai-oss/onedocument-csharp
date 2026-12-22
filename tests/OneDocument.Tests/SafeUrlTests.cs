using RecursiveAI.OneDocument.Tests.Links;

namespace RecursiveAI.OneDocument.Tests;

public class SafeUrlTests
{
    [Fact]
    public void Only_known_addresses_are_links()
    {
        foreach (string url in LinkCases.Refused.Concat(["\u0001javascript:alert(1)\u001f", "javascript:\u0000", "a\uFFFE", "a\uFFFF", "a\u000Bb", "/\uD800/host", "\\\uDC00\\host", "java\uD800script:alert(1)", "a\uD800", "\uDC00", "", "  "]))
        {
            Assert.True(SafeUrl.Link(url, file: false) is null, url);
        }

        foreach (string url in LinkCases.Kept)
        {
            Assert.Equal(url, SafeUrl.Link(url, file: true));
        }

        Assert.Equal("https://a.example/\U0001F600", SafeUrl.Link("https://a.example/\U0001F600", file: true));
        Assert.Equal("https://a.example/x y", SafeUrl.Link(" \u0001ht\ttps://a.exa\r\nmple/x y ", file: true));
    }

    [Fact]
    public void A_file_address_is_a_link_only_where_the_writer_takes_it()
    {
        Assert.Null(SafeUrl.Link("file:///C:/a", file: false));
        Assert.Equal("file:///C:/a", SafeUrl.Link("file:///C:/a", file: true));
    }

    [Theory]
    [InlineData("http://a.example/i.png")]
    [InlineData("https://a.example/i.png")]
    [InlineData("i.png")]
    [InlineData("data:image/png;base64,AAAA")]
    [InlineData("DATA:IMAGE/JPEG,x")]
    public void Fetched_addresses_that_are_kept(string url) => Assert.Equal(url, SafeUrl.Resource(url));

    [Theory]
    [InlineData("javascript:alert(1)")]
    [InlineData("file:///etc/passwd")]
    [InlineData("///a.example/i.png")]
    [InlineData("/\\a.example/i.png")]
    [InlineData("\\/a.example/i.png")]
    [InlineData(" \t//a.example/i.png")]
    [InlineData("mailto:a@example.com")]
    [InlineData("tel:1")]
    [InlineData("ftp://a.example/i.png")]
    [InlineData("cid:x")]
    [InlineData("//a.example/i.png")]
    [InlineData("\\\\a\\i.png")]
    [InlineData("data:text/html,<script>")]
    [InlineData("data:image/svg+xml,<svg onload=x>")]
    [InlineData("data:IMAGE/SVG+XML;base64,AAAA")]
    [InlineData("data:image/svg+xml ;base64,AAAA")]
    [InlineData("data:image/svg,x")]
    [InlineData("data:image/png")]
    [InlineData("data:,x")]
    [InlineData("vbscript:x")]
    public void Fetched_addresses_that_are_left_out(string url) => Assert.Null(SafeUrl.Resource(url));
}
