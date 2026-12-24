using System.Diagnostics;
using RecursiveAI.OneDocument.Templating;

namespace RecursiveAI.OneDocument.Documents.Tests;

// A style sheet of many descendant selectors over deeply nested content costs the product of rules, elements and depth to apply,
// far more than the size of the page suggests. The caller's token has to stop it.
public sealed class HtmlCancellationTests
{
    // In a table, because the reader places all cells of a table before it looks at their content.
    private static string Costly() =>
        "<style>" + string.Concat(Enumerable.Repeat("div div div td{color:red}", 2000)) + "</style>"
        + string.Concat(Enumerable.Repeat("<div>", 150)) + "<table>" + string.Concat(Enumerable.Repeat("<tr><td>a</td></tr>", 16_000))
        + "</table>" + string.Concat(Enumerable.Repeat("</div>", 150));

    [Fact]
    public void Html_import_stops_when_cancelled() => Stops(ct => Document.FromHtml(Costly(), cancellationToken: ct).Dispose());

    [Fact]
    public void Raw_html_in_markdown_stops_when_cancelled() => Stops(ct => Document.ParseMarkdown("<div>" + Costly() + "</div>", cancellationToken: ct).Dispose());

    [Fact]
    public void The_html_tag_of_a_template_stops_when_cancelled()
    {
        DocumentFormats.Register(Formats.FormatRegistry.Default);
        using Document doc = TestDocs.Open("<w:p><w:r><w:t>{% html h %}</w:t></w:r></w:p>");
        Stops(ct => Template.Render(doc, new Dictionary<string, object?> { ["h"] = Costly() }, cancellationToken: ct));
    }

    private static void Stops(Action<CancellationToken> work)
    {
        using var source = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));
        var watch = Stopwatch.StartNew();
        Assert.ThrowsAny<OperationCanceledException>(() => work(source.Token));

        // Without the token the work runs for tens of seconds; the margin is for slow and busy machines.
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(10), "took " + watch.Elapsed);
    }
}
