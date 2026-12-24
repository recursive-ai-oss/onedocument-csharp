using System.Text;
using System.Text.RegularExpressions;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Documents.Tests;

public class HtmlExportTextBoxTests
{
    private const string Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    private static Document Build(string body)
    {
        // Forty levels of DrawingML boxes are about 400 elements deep.
        var p = OpcPackage.Create(new OfficeLimits { MaxXmlDepth = 1000 });
        p.SetRelationships(null, [new Relationship("rId1", Rel + "officeDocument", "word/document.xml")]);
        const string ns = "xmlns:w=\"" + TestDocs.WNs + "\" xmlns:r=\"" + TestDocs.RNs + "\" xmlns:v=\"urn:schemas-microsoft-com:vml\"" +
            " xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"" +
            " xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"";
        p.AddPart("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            Encoding.UTF8.GetBytes("<w:document " + ns + "><w:body>" + body + "</w:body></w:document>"));
        p.AddPart("/word/media/image1.png", "image/png", Convert.FromBase64String(Png));
        p.SetRelationships("/word/document.xml", [new Relationship("rId5", Rel + "image", "media/image1.png")]);
        return Document.FromPackage(p);
    }

    private static string Para(string text) => "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";

    private static string Vml(string content) =>
        "<w:pict><v:shape style=\"width:100pt;height:100pt\"><v:textbox><w:txbxContent>" + content + "</w:txbxContent></v:textbox></v:shape></w:pict>";

    private static string Wsp(string content) =>
        "<wps:wsp><wps:txbx><w:txbxContent>" + content + "</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>";

    private static string Drawing(string graphic, string alt, int cx) =>
        "<w:drawing><wp:inline><wp:extent cx=\"" + cx + "\" cy=\"" + cx + "\"/><wp:docPr id=\"1\" name=\"d\" descr=\"" + alt + "\"/><a:graphic><a:graphicData>" +
        graphic + "</a:graphicData></a:graphic></wp:inline></w:drawing>";

    private static string Picture(string alt, int cx) => Drawing("<a:blip r:embed=\"rId5\"/>", alt, cx);

    private static string Choice(string choice, string fallback) =>
        "<mc:AlternateContent><mc:Choice Requires=\"wps\">" + choice + "</mc:Choice><mc:Fallback>" + fallback + "</mc:Fallback></mc:AlternateContent>";

    // The copy a reader must pass over holds "fb", so that writing it shows.
    private static string Box(string form, string content) => form switch
    {
        "vml" => Vml(content),
        "wps" => Drawing(Wsp(content), "box", 1270000),
        "choice" => Choice(Drawing(Wsp(content), "box", 1270000), Vml(Para("fb"))),
        // Copies inside one drawing, as in a group of shapes.
        _ => Drawing(Choice(Wsp(content), Wsp(Para("fb"))), "box", 1270000),
    };

    private static string Export(Document d) => d.ToHtml(new HtmlExportOptions { Fragment = true });

    [Theory]
    [InlineData("vml", 2)]
    [InlineData("wps", 2)]
    [InlineData("choice", 2)]
    [InlineData("group", 2)]
    [InlineData("vml", 40)]
    [InlineData("wps", 40)]
    [InlineData("choice", 40)]
    [InlineData("group", 40)]
    public void Text_in_nested_boxes_is_written_once_in_document_order(string form, int levels)
    {
        string body = Para("leaf");
        for (int i = levels; i > 0; i--)
        {
            body = "<w:p><w:r><w:t>L" + i + "</w:t></w:r><w:r>" + Box(form, body) + "</w:r></w:p>";
        }

        using Document d = Build(body);
        string html = Export(d);
        IEnumerable<string> expected = Enumerable.Range(1, levels).Select(i => "L" + i).Append("leaf");
        Assert.Equal(expected, Regex.Matches(html, "L[0-9]+|leaf|fb").Select(m => m.Value));
        Assert.Equal(levels, Regex.Count(html, "<div class=\"textbox\">"));
        Assert.Equal(levels, d.ExportLoss!.CountOf("loss.html-text-boxes"));
        Assert.Equal(0, d.ExportLoss.CountOf("loss.html-drawings"));
    }

    [Theory]
    [InlineData("vml")]
    [InlineData("wps")]
    public void A_picture_in_a_box_is_written_once_with_its_own_text_and_size(string form)
    {
        using Document d = Build("<w:p><w:r>" + Box(form, "<w:p><w:r>" + Picture("inner", 95250) + "</w:r></w:p>") + "</w:r></w:p>");
        string html = Export(d);
        Assert.Equal(1, Regex.Count(html, "<img "));
        Assert.Matches("<div class=\"textbox\"><p[^>]*><img [^>]*alt=\"inner\" width=\"10\" height=\"10\">", html);
    }

    [Fact]
    public void A_drawing_with_a_picture_and_a_box_keeps_its_own_picture_text_and_size()
    {
        string inner = "<w:p><w:r>" + Picture("inner", 95250) + "</w:r></w:p>";
        using Document d = Build("<w:p><w:r>" + Drawing(Wsp(inner) + "<a:blip r:embed=\"rId5\"/>", "outer", 190500) + "</w:r></w:p>");
        string html = Export(d);
        Assert.Equal(["alt=\"outer\" width=\"20\"", "alt=\"inner\" width=\"10\""], Regex.Matches(html, "alt=\"[a-z]+\" width=\"[0-9]+\"").Select(m => m.Value));
    }
}
