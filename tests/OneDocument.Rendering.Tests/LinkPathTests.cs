using System.Text;
using System.Xml.Linq;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;
using RecursiveAI.OneDocument.Presentations;

namespace RecursiveAI.OneDocument.Rendering.Tests;

/// <summary>The links of rendered .docx and .pptx files, in SVG and PDF: scripts and data are left out, network and file paths stay as written.</summary>
public sealed class LinkPathTests
{
    static LinkPathTests() => RenderingFormats.Register(RecursiveAI.OneDocument.Formats.FormatRegistry.Default);

    private const string Hyperlink = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

    private static readonly string[] Refused =
    [
        "javascript:alert(1)", "JaVaScRiPt:alert(1)", " javascript:alert(1)", "vbscript:msgbox(1)", "data:text/html,x", "/\\host.example\\x", "\\/host.example/x",
    ];

    private static readonly string[] Kept =
    [
        "\\\\host.example\\share\\a.docx", "//host.example/share/a.docx", "file:///C:/dir/a.docx", "file:\\\\\\host.example\\share\\a.docx", "https://a.example/", "http://a.example/x", "mailto:a@example.com",
    ];

    private static string Attr(string v) => v.Replace("&", "&amp;").Replace("<", "&lt;").Replace("\"", "&quot;");

    private static byte[] Docx(string url) => TestDocx.Bytes(
        "<w:p><w:hyperlink r:id=\"rId7\"><w:r><w:t>here</w:t></w:r></w:hyperlink></w:p>",
        extraRels: "<Relationship Id=\"rId7\" Type=\"" + Hyperlink + "\" Target=\"" + Attr(url) + "\" TargetMode=\"External\"/>");

    private static byte[] Pptx(string url) => TestPptx.Build(new TestPptx.Deck
    {
        Slides =
        [
            new TestPptx.SlideSpec
            {
                Shapes = TestPptx.Box(2, 40, 40, 400, 100, "<a:p>" + TestPptx.R("here", "<a:hlinkClick r:id=\"rId9\"/>") + "</a:p>"),
                Relationships = [("rId9", "hyperlink", Attr(url), true)],
            },
        ],
    });

    private static string[] SvgLinks(OfficeFile file)
    {
        using var ms = new MemoryStream();
        PageExporter.Export(file, ms, PageImageFormat.Svg, new PageExportOptions { Layout = new LayoutOptions { Fonts = TestFonts.Library } });
        return [.. XDocument.Parse(Encoding.UTF8.GetString(ms.ToArray())).Descendants(XName.Get("a", "http://www.w3.org/2000/svg"))
            .Select(static a => (string)a.Attribute(XName.Get("href", "http://www.w3.org/1999/xlink"))!).Distinct()];
    }

    private static string[] PdfLinks(OfficeFile file)
    {
        using var ms = new MemoryStream();
        file.SaveAs(ms, OfficeFormat.Pdf);
        using var pdf = OnePdf.PdfDocument.Open(ms.ToArray());
        return [.. pdf.Pages.SelectMany(static p => p.Annotations).Select(static a => a.Uri).OfType<string>().Distinct()];
    }

    private static OfficeFile Open(string kind, string url) => kind == "docx"
        ? Document.Open(new MemoryStream(Docx(url)))
        : Presentation.Open(new MemoryStream(Pptx(url)));

    [Theory]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Svg_and_pdf_links(string kind)
    {
        foreach (string url in Refused.Concat(Kept))
        {
            string[] expected = Kept.Contains(url) ? [url] : [];
            using OfficeFile file = Open(kind, url);
            Assert.Equal(expected, SvgLinks(file));
            // The PDF writer percent-encodes a backslash, which a URI cannot hold.
            Assert.Equal(expected.Select(static u => u.Replace("\\", "%5C", StringComparison.Ordinal)), PdfLinks(file));
        }
    }
}
