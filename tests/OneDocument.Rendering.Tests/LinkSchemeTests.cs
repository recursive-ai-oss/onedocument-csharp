using System.Numerics;
using System.Text;
using System.Xml.Linq;
using OneRender.Painting;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;
using RecursiveAI.OneDocument.Rendering.Svg;
using RecursiveAI.OneDocument.Tests.Links;

namespace RecursiveAI.OneDocument.Rendering.Tests;

/// <summary>SVG pages carry only known kinds of link.</summary>
public sealed class LinkSchemeTests
{
    private static readonly XName Href = XName.Get("href", "http://www.w3.org/1999/xlink");

    private static string[] Links(string svg) =>
        [.. XDocument.Parse(svg).Descendants(XName.Get("a", "http://www.w3.org/2000/svg")).Select(a => (string)a.Attribute(Href)!)];

    [Fact]
    public void A_display_list_link_is_written_only_for_a_known_address()
    {
        uint id = 0;
        foreach (string url in LinkCases.Refused.Concat(LinkCases.Kept))
        {
            var list = new DisplayList();
            list.BeginTag(ItemId.Of(++id), TagRole.Link, linkTarget: url);
            list.FillRect(ItemId.Of(++id), new OneRender.Painting.RectF(0, 0, 1, 1), new PaintColor(0, 0, 0, 1));
            list.EndTag();
            list.Validate();
            string[] links = Links(SvgWriter.ToSvg(list, new SvgOptions { Width = 10, Height = 10 }));
            Assert.Equal(LinkCases.Kept.Contains(url) ? [url] : [], links);
        }
    }

    [Fact]
    public void A_rendered_document_links_only_known_addresses()
    {
        const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
        byte[] docx = TestDocx.Bytes(
            "<w:p><w:hyperlink r:id=\"rId7\"><w:r><w:t>bad</w:t></w:r></w:hyperlink></w:p><w:p><w:hyperlink r:id=\"rId8\"><w:r><w:t>good</w:t></w:r></w:hyperlink></w:p>",
            extraRels: "<Relationship Id=\"rId7\" Type=\"" + rel + "\" Target=\"javascript:alert(1)\" TargetMode=\"External\"/><Relationship Id=\"rId8\" Type=\"" + rel + "\" Target=\"https://a.example/\" TargetMode=\"External\"/>");
        using Document d = Document.Open(new MemoryStream(docx));
        using var ms = new MemoryStream();
        PageExporter.Export(d, ms, PageImageFormat.Svg, new PageExportOptions { Layout = new LayoutOptions { Fonts = TestFonts.Library } });
        Assert.Equal(["https://a.example/"], Links(Encoding.UTF8.GetString(ms.ToArray())).Distinct());
    }
}
