using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Presentations.Tests;

/// <summary>Deleting a slide that other parts link to must leave no relationship, and no use of one, behind.</summary>
public class SlideDeleteLinkTests
{
    private const string Jump = "ppaction://hlinksldjump";
    private const string Strict = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    private static string Link(string element, string id, string extra = "") =>
        "<a:" + element + " r:id=\"" + id + "\" action=\"" + Jump + "\"" + extra + "/>";

    private static string Run(string text, string inside) => "<a:r><a:rPr lang=\"en-US\">" + inside + "</a:rPr><a:t>" + text + "</a:t></a:r>";

    private static string Shape(int id, string onShape, string runs, string end = "") =>
        "<p:sp><p:nvSpPr><p:cNvPr id=\"" + id + "\" name=\"S" + id + "\">" + onShape + "</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>" +
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>" + runs + (end.Length == 0 ? "" : "<a:endParaRPr lang=\"en-US\">" + end + "</a:endParaRPr>") + "</a:p></p:txBody></p:sp>";

    private static string LinkTo(Presentation deck, string source, Slide target) =>
        Decks.Attach(deck, source, "slide", target.PartName, Decks.Pml + "slide+xml", []);

    // Every internal relationship reaches a part, and every r:id in an XML part names a relationship of that part.
    private static void AssertConsistent(byte[] saved)
    {
        using Presentation deck = Decks.Reopen(saved);
        foreach (string? source in deck.Package.Parts.Select(p => (string?)p.Name).Prepend(null))
        {
            foreach (Relationship r in deck.Package.GetRelationships(source))
            {
                if (r.TargetMode == RelationshipTargetMode.Internal)
                {
                    Assert.True(deck.ResolveTarget(source, r) is not null, source + " " + r.Id + " -> " + r.Target);
                }
            }
        }

        foreach ((string name, byte[] bytes) in Decks.Entries(saved))
        {
            if (!name.EndsWith(".xml", StringComparison.Ordinal) || name.StartsWith('['))
            {
                continue;
            }

            var ids = deck.Package.GetRelationships("/" + name).Select(r => r.Id).ToHashSet(StringComparer.Ordinal);
            foreach (System.Xml.Linq.XAttribute a in System.Xml.Linq.XDocument.Load(new MemoryStream(bytes)).Descendants().SelectMany(e => e.Attributes()))
            {
                if (a.Name.LocalName == "id" && (a.Name.NamespaceName == Decks.R || a.Name.NamespaceName == Strict) && a.Value.Length > 0)
                {
                    Assert.True(ids.Contains(a.Value), name + " uses " + a.Value);
                }
            }
        }

        Assert.Empty(deck.Defects);
    }

    private static byte[] LinkedDeck()
    {
        using Presentation deck = Presentation.Create();
        Decks.AddNotesMaster(deck);
        SlideLayout blank = Decks.Layout(deck, "Blank");
        Slide a = deck.AddSlide(blank);
        Slide b = deck.AddSlide(blank);
        Slide c = deck.AddSlide(blank);

        // Runs, the paragraph end, a shape, hover, a picture, a Strict-namespace attribute; web and next-slide links that stay.
        string jump = LinkTo(deck, a.PartName, b);
        var web = new List<Relationship>(deck.Package.GetRelationships(a.PartName))
        {
            new("rId50", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", "https://example.invalid/", RelationshipTargetMode.External),
        };
        deck.Package.SetRelationships(a.PartName, web);
        string strict = "<a:hlinkClick xmlns:s=\"" + Strict + "\" s:id=\"" + jump + "\" action=\"" + Jump + "\"/>";
        Decks.AddShapeXml(a, Shape(
            2,
            "",
            Run("jump", Link("hlinkClick", jump)) + Run("hover", Link("hlinkMouseOver", jump)) + Run("strict", strict) +
            Run("web", "<a:hlinkClick r:id=\"rId50\"/>") + Run("next", "<a:hlinkClick r:id=\"\" action=\"ppaction://hlinkshowjump?jump=nextslide\"/>"),
            Link("hlinkClick", jump)));
        Decks.AddShapeXml(a, Shape(3, Link("hlinkClick", jump) + Link("hlinkHover", jump), Run("button", "")));
        string png = Decks.Attach(deck, a.PartName, "image", "/ppt/media/p.png", "image/png", [1]);
        Decks.AddShapeXml(a, Decks.Picture(4, png).Replace("descr=\"alt 4\"/>", "descr=\"alt 4\">" + Link("hlinkClick", jump) + "</p:cNvPr>", StringComparison.Ordinal));
        string wav = Decks.Attach(deck, a.PartName, "audio", "/ppt/media/click.wav", "audio/wav", [2]);
        Decks.AddShapeXml(a, Shape(5, "<a:hlinkClick r:id=\"" + jump + "\" action=\"" + Jump + "\"><a:snd r:embed=\"" + wav + "\" name=\"click\"/></a:hlinkClick>", Run("loud", "")));

        // A notes page of another slide, and a layout.
        c.SetNotesText("see");
        string fromNotes = LinkTo(deck, c.Notes!.PartName, b);
        Decks.AddShapeXml(c.Notes!, Shape(9, "", Run("in notes", Link("hlinkClick", fromNotes))));
        string fromLayout = LinkTo(deck, blank.PartName, b);
        Decks.AddShapeXml(blank, Shape(9, "", Run("on layout", Link("hlinkClick", fromLayout))));

        // The outline view lists slides by relationship; a custom show may use a second relationship to the same slide.
        deck.Package.AddPart("/ppt/viewProps.xml", Decks.Pml + "viewProps+xml", Decks.Utf8(
            "<p:viewPr xmlns:r=\"" + Decks.R + "\" xmlns:p=\"" + Decks.P + "\"><p:outlineViewPr><p:cViewPr><p:scale><a:sx xmlns:a=\"" + Decks.A + "\" n=\"1\" d=\"1\"/><a:sy xmlns:a=\"" + Decks.A + "\" n=\"1\" d=\"1\"/></p:scale><p:origin x=\"0\" y=\"0\"/></p:cViewPr><p:sldLst><p:sld r:id=\"rId1\"/></p:sldLst></p:outlineViewPr></p:viewPr>"));
        deck.Package.SetRelationships("/ppt/viewProps.xml", [new("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide", Presentation.RelativeTarget("/ppt/viewProps.xml", b.PartName))]);
        Decks.Attach(deck, deck.MainPartName, "viewProps", "/ppt/viewProps.xml", Decks.Pml + "viewProps+xml", []);
        string second = LinkTo(deck, deck.MainPartName, b);
        deck.Markup.FindChild(RecursiveAI.OneDocument.Schema.SchemaNamespace.Presentation, "notesSz"u8)!.Value.Node.InsertXmlAfter(Decks.Utf8(
            "<p:custShowLst><p:custShow name=\"Show\" id=\"0\"><p:sldLst><p:sld r:id=\"" + second + "\"/></p:sldLst></p:custShow></p:custShowLst>"));

        // A relationship with no element using it.
        Decks.Attach(deck, c.PartName, "slide", b.PartName, Decks.Pml + "slide+xml", []);
        return Decks.Save(deck);
    }

    [Fact]
    public void DeletingALinkedSlideRemovesEveryLinkToIt()
    {
        byte[] before = LinkedDeck();
        AssertConsistent(before);
        using Presentation deck = Decks.Reopen(before);
        string gone = deck.Slides[1].PartName;
        deck.DeleteSlide(deck.Slides[1]);
        byte[] after = Decks.Save(deck);
        AssertConsistent(after);

        string first = Decks.Xml(after, "ppt/slides/slide1.xml");
        Assert.DoesNotContain("s:id=", first);
        Assert.DoesNotContain("hlinkMouseOver", first);
        Assert.DoesNotContain("hlinkHover", first);
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(first, "hlinksldjump|hlinkshowjump"));
        Assert.Contains("<a:hlinkClick r:id=\"rId50\"/>", first);
        Assert.Contains("action=\"ppaction://noaction\"><a:snd ", first);
        foreach (string text in new[] { "jump", "hover", "strict", "web", "next", "button", "loud" })
        {
            Assert.Contains("<a:t>" + text + "</a:t>", first);
        }

        Assert.Contains("<a:t>in notes</a:t>", Decks.Xml(after, "ppt/notesSlides/" + deck.Slides[1].Notes!.PartName.Split('/')[^1]));
        using Presentation again = Decks.Reopen(after);
        Assert.Null(again.Package.FindPart(gone));
        Assert.Empty(Assert.Single(again.CustomShows).Slides);
        Assert.DoesNotContain("<p:sld ", Decks.Xml(after, "ppt/viewProps.xml"));

        // Only the parts that named the slide, the lists and the removed parts differ.
        List<string> changed = Decks.Changed(before, after);
        Assert.DoesNotContain("ppt/slideMasters/slideMaster1.xml", changed);
        Assert.DoesNotContain("ppt/theme/theme1.xml", changed);
        Assert.DoesNotContain("ppt/slides/slide3.xml", changed);
        Assert.Contains("ppt/slides/_rels/slide3.xml.rels", changed);

        // The cleaned slide can still be copied.
        deck.DuplicateSlide(deck.Slides[0]);
        AssertConsistent(Decks.Save(deck));
    }

    [Fact]
    public void ExtractedSlidesCarryNoLinkToTheSlidesLeftOut()
    {
        using Presentation deck = Decks.Reopen(LinkedDeck());
        using Presentation first = deck.ExtractSlides(0, 1);
        AssertConsistent(Decks.Save(first));
    }

    [Fact]
    public void EditsAlreadyMadeToALinkingSlideAreKept()
    {
        using Presentation deck = Decks.Reopen(LinkedDeck());
        Slide a = deck.Slides[0];
        Decks.AddShapeXml(a, Shape(20, "", Run("added", "")));
        deck.DeleteSlide(deck.Slides[1]);
        byte[] after = Decks.Save(deck);
        AssertConsistent(after);
        Assert.Contains("<a:t>added</a:t>", Decks.Xml(after, "ppt/slides/slide1.xml"));
    }
}
