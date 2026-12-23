using OneFont;
using OneImage;
using OneImage.Svg;
using OneRender.Fonts;
using OneRender.Painting;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Layout;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Rendering.Svg;
using RecursiveAI.OneDocument.Spreadsheets;
using RecursiveAI.OneDocument.Tests.Links;
using System.Globalization;
using System.Numerics;
using System.Text;
using System.Xml.Linq;

namespace RecursiveAI.OneDocument.Rendering.Tests;

/// <summary>A value from a document stays a value in SVG pages.</summary>
public sealed class SvgEscapingTests
{
    private static readonly string[] Hostile =
    [
        "</title></svg><script>alert(1)</script>", "\"><script/>", "' onload='alert(1)", "--><![CDATA[x]]>", "</style><!--",
    ];

    private static string Attr(string v) => v.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    // The elements and attribute names of an SVG page.
    private static string Shape(string svg) => string.Join('\n', XDocument.Parse(svg).Descendants()
        .Select(static e => e.Name.LocalName + " " + string.Join(' ', e.Attributes().Select(static a => a.Name.LocalName))));

    private static string Page(byte[] docx, FontLibrary fonts, Action<Document>? change = null)
    {
        using Document d = Document.Open(new MemoryStream(docx));
        change?.Invoke(d);
        using var ms = new MemoryStream();
        PageExporter.Export(d, ms, PageImageFormat.Svg, new PageExportOptions { Layout = new LayoutOptions { Fonts = fonts }, SvgGlyphMode = SvgGlyphMode.Text });
        return Encoding.UTF8.GetString(ms.ToArray());
    }

    [Fact]
    public void Title_language_alternate_text_and_text_stay_values()
    {
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
        string Make(string v) => Page(
            TestDocx.Bytes(
                "<w:p><w:r><w:rPr><w:lang w:val=\"" + Attr(v) + "\"/></w:rPr><w:t xml:space=\"preserve\">" + Attr(v) + "</w:t></w:r></w:p>" +
                "<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"95250\" cy=\"95250\"/><wp:docPr id=\"1\" name=\"p\" descr=\"" + Attr(v) +
                "\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:blipFill><a:blip r:embed=\"rId5\"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>",
                extraRels: "<Relationship Id=\"rId5\" Type=\"" + TestDocx.R + "/image\" Target=\"media/a.png\"/>",
                extraParts: [("word/media/a.png", Convert.FromBase64String(png))]),
            TestFonts.Library,
            d => d.Properties.Core.Title = v);

        string expected = Shape(Make("Name"));
        foreach (string v in Hostile)
        {
            Assert.Equal(expected.Split('\n').Select(static l => l.Split(' ')[0]).Distinct().Order(), Shape(Make(v)).Split('\n').Select(static l => l.Split(' ')[0]).Distinct().Order());
            XDocument page = XDocument.Parse(Make(v));
            Assert.Contains(page.Descendants().Where(static e => e.Name.LocalName == "title"), e => e.Value == v);
            Assert.DoesNotContain(page.Descendants().Attributes(), static a => a.Name.LocalName.StartsWith("on", StringComparison.Ordinal));
        }
    }

    [Fact]
    public void An_embedded_svg_picture_is_never_copied_into_the_page()
    {
        byte[] docx = TestDocx.Bytes(
            "<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"952500\" cy=\"952500\"/><wp:docPr id=\"1\" name=\"p\"/>" +
            "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:blipFill><a:blip r:embed=\"rId5\"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>",
            extraRels: "<Relationship Id=\"rId5\" Type=\"" + TestDocx.R + "/image\" Target=\"media/a.svg\"/>",
            extraParts: [("word/media/a.svg", Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"10\" height=\"10\" onload=\"alert(1)\"><script>alert(2)</script><rect width=\"10\" height=\"10\"/></svg>"))]);
        string svg = Page(docx, TestFonts.Library);
        Assert.DoesNotContain("alert", svg, StringComparison.Ordinal);
        Assert.DoesNotContain("<script", svg, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("a\"/><script>1,'", "'a\\22 /\\3e \\3c script\\3e 1,\\27 '")]
    [InlineData("x;}url(//e/a)yz", "'x\\3b }url(//e/a)yz'")]
    [InlineData("A, serif and so", "'A, serif and so'")]
    [InlineData("Acme Face Two 2", "'Acme Face Two 2'")]
    [InlineData("Acme Face Three", "Acme Face Three")]
    public void A_font_family_name_is_written_as_one_name(string family, string written)
    {
        // Liberation Mono under another name of the same length, as a font embedded in a document may call itself.
        Assert.Equal("Liberation Mono".Length, family.Length);
        byte[] font = DefaultFonts.Faces.First(static f => f.Family == "Liberation Mono" && f.Weight == 400 && f.Slant == FontSlant.Normal).ReadAllBytes();
        foreach (Encoding encoding in new[] { Encoding.BigEndianUnicode, Encoding.ASCII })
        {
            byte[] find = encoding.GetBytes("Liberation Mono");
            byte[] replace = encoding.GetBytes(family);
            for (int i = font.AsSpan().IndexOf(find); i >= 0; i = font.AsSpan().IndexOf(find))
            {
                replace.CopyTo(font, i);
            }
        }

        var fonts = FontLibrary.CreateDefault();
        fonts.AddFont(font);
        string name = Attr(family);
        string svg = Page(TestDocx.Bytes("<w:p><w:r><w:rPr><w:rFonts w:ascii=\"" + name + "\" w:hAnsi=\"" + name + "\"/></w:rPr><w:t>Hi</w:t></w:r></w:p>"), fonts);
        XElement text = XDocument.Parse(svg).Descendants().First(static e => e.Name.LocalName == "text");
        Assert.Equal(written, (string)text.Attribute("font-family")!);
    }

    [Fact]
    public void A_link_with_an_unpaired_surrogate_is_not_written()
    {
        var list = new DisplayList();
        list.BeginTag(ItemId.Of(1), TagRole.Link, linkTarget: "/\uD800/host");
        list.FillRect(ItemId.Of(2), new OneRender.Painting.RectF(0, 0, 1, 1), new PaintColor(0, 0, 0, 1));
        list.EndTag();
        list.Validate();
        Assert.DoesNotContain("<a ", SvgWriter.ToSvg(list, new SvgOptions { Width = 10, Height = 10 }), StringComparison.Ordinal);
    }

    private sealed class UntypedImage : ISvgImageSource
    {
        public bool TryGetImage(ImageHandle handle, out SvgImageData data)
        {
            data = new SvgImageData([1, 2, 3], null!, 1, 1);
            return true;
        }
    }

    [Fact]
    public void A_picture_without_a_media_type_is_written_with_an_empty_one()
    {
        var list = new DisplayList();
        var box = new OneRender.Painting.RectF(0, 0, 1, 1);
        list.DrawImage(ItemId.Of(1), new ImageHandle(1), OneRender.Painting.RectF.Empty, box);
        list.Validate();
        string svg = SvgWriter.ToSvg(list, new SvgOptions { Width = 10, Height = 10, Images = new UntypedImage() });
        Assert.Contains("data:;base64,AQID", svg, StringComparison.Ordinal);
    }
}
