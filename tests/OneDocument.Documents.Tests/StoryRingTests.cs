using System.Text;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Documents.Tests;

// Notes and comments are found by id, so a file can make one lead back to itself or to a chain as long as it likes.
public class StoryRingTests
{
    private const string RelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    public static TheoryData<int> Stacks => [256 << 10, 1 << 20];

    // A story is "f", "e" or "c" and its id; each entry says which stories the text of one refers to.
    public static TheoryData<string, int> Rings()
    {
        var data = new TheoryData<string, int>();
        foreach (string ring in (string[])["f1>f1", "e1>e1", "c1>c1", "f1>e1 e1>f1", "c1>f1 f1>c1", "e1>c1 c1>e1", "f1>f2 f2>f3 f3>f1"])
        {
            data.Add(ring, 256 << 10);
            data.Add(ring, 1 << 20);
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(Rings))]
    public void Rtf_cuts_a_ring_of_notes_and_says_where(string ring, int stack) => SmallStack.Run(() =>
    {
        using Document d = Stories(ring);

        string rtf = Save(d, OfficeFormat.Rtf);

        Assert.Contains("text of " + ring[..2], rtf);
        Assert.Equal(1, d.ExportLoss!.CountOf("loss.rtf-note-loop"));
        Assert.Contains("/word/", d.ExportLoss.Items.Single(i => i.Code == "loss.rtf-note-loop").Message);
    }, stack);

    [Theory]
    [MemberData(nameof(Stacks))]
    public void Rtf_cuts_a_ring_reached_from_a_header(int stack) => SmallStack.Run(() =>
    {
        using Document d = Stories("f1>f1", header: true);

        Save(d, OfficeFormat.Rtf);

        Assert.Equal(1, d.ExportLoss!.CountOf("loss.rtf-note-loop"));
    }, stack);

    [Theory]
    [MemberData(nameof(Stacks))]
    public void Rtf_follows_a_chain_of_notes_only_so_far(int stack) => SmallStack.Run(() =>
    {
        using Document d = Stories(Chain("f", 20_000));

        var e = Assert.Throws<OfficeLimitException>(() => Save(d, OfficeFormat.Rtf));

        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
    }, stack);

    [Fact]
    public void Rtf_writes_a_note_referred_to_from_many_notes_once_inside_them()
    {
        // Each note refers to the next one twice; writing every path would double the output at each step.
        using Document d = Stories(string.Join(' ', Enumerable.Range(1, 60).Select(i => $"f{i}>f{i + 1} f{i}>f{i + 1}")));

        string rtf = Save(d, OfficeFormat.Rtf);

        Assert.Contains("text of f61", rtf);
        Assert.True(rtf.Length < 100_000);
        Assert.Equal(60, d.ExportLoss!.CountOf("loss.rtf-note-repeated"));
    }

    [Theory]
    [MemberData(nameof(Rings))]
    public void OpenDocument_cuts_a_ring_of_notes_and_says_where(string ring, int stack) => SmallStack.Run(() =>
    {
        using Document d = Stories(ring);

        var output = new MemoryStream();
        d.SaveAs(output, OfficeFormat.Odt);

        Assert.NotEqual(0, output.Length);
        Assert.Contains("/word/", d.ExportLoss!.Items.Single(i => i.Code == "loss.note-loop").Message);
    }, stack);

    [Theory]
    [MemberData(nameof(Rings))]
    public void Html_lists_each_note_of_a_ring_once(string ring, int stack) => SmallStack.Run(() =>
    {
        using Document d = Stories(ring);

        string html = Save(d, OfficeFormat.Html);

        Assert.Contains("body", html);
        if (!ring.Contains('c'))
        {
            Assert.Contains("text of " + ring[..2], html);
            Assert.Contains("/word/", d.ExportLoss!.Items.Single(i => i.Code == "loss.html-note-repeated").Message);
        }
    }, stack);

    [Theory]
    [MemberData(nameof(Stacks))]
    public void Markdown_and_text_keep_a_ring_of_notes(int stack) => SmallStack.Run(() =>
    {
        using Document d = Stories("f1>f2 f2>f1 f1>f1");

        Assert.Contains("text of f2", Save(d, OfficeFormat.Markdown));
        var text = new StringWriter();
        d.ExtractText(text);
        Assert.Contains("text of f2", text.ToString());
    }, stack);

    [Theory]
    [InlineData("ODT", 256 << 10)]
    [InlineData("ODT", 1 << 20)]
    [InlineData("HTML", 256 << 10)]
    [InlineData("HTML", 1 << 20)]
    public void A_long_chain_of_notes_is_followed_only_so_far(string format, int stack) => SmallStack.Run(() =>
    {
        using Document d = Stories(Chain("f", 20_000));

        var e = Assert.Throws<OfficeLimitException>(() => Save(d, format == "ODT" ? OfficeFormat.Odt : OfficeFormat.Html));

        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
    }, stack);

    [Theory]
    [InlineData(OfficeFormat.Html, "loss.html-note-repeated")]
    [InlineData(OfficeFormat.Odt, "loss.note-repeated")]
    public void A_note_referred_to_from_many_notes_is_written_once_inside_them(OfficeFormat format, string code)
    {
        using Document d = Stories(string.Join(' ', Enumerable.Range(1, 60).Select(i => $"f{i}>f{i + 1} f{i}>f{i + 1}")));

        var output = new MemoryStream();
        d.SaveAs(output, format);

        Assert.True(output.Length < 100_000);
        Assert.Equal(60, d.ExportLoss!.CountOf(code));
    }

    [Theory]
    [MemberData(nameof(Stacks))]
    public void Comments_that_reply_to_each_other_can_be_replied_to_and_removed(int stack) => SmallStack.Run(() =>
    {
        using Document d = Replies(3, ring: true);

        d.Comments.Reply(d.Comments[0], "a", "b");

        Assert.True(d.Comments.Remove(d.Comments[0]));
        Assert.Empty(d.Comments);
    }, stack);

    [Theory]
    [MemberData(nameof(Stacks))]
    public void A_long_chain_of_replies_is_removed_whole(int stack) => SmallStack.Run(() =>
    {
        using Document d = Replies(1_000, ring: false);

        Assert.True(d.Comments.Remove(d.Comments[0]));

        Assert.Empty(d.Comments);
    }, stack);

    // Each comment replies to the one before it; in a ring the first replies to the last.
    private static Document Replies(int count, bool ring)
    {
        const string w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        const string w15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        InMemoryPackage p = TestDocs.Package("<w:p><w:r><w:t>body</w:t></w:r><w:r><w:commentReference w:id=\"0\"/></w:r></w:p>");
        string comments = string.Concat(Enumerable.Range(0, count).Select(i =>
            $"<w:comment w:id=\"{i}\"><w:p w14:paraId=\"{i + 1:X8}\"><w:r><w:t>c</w:t></w:r></w:p></w:comment>"));
        p.AddPart("/word/comments.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
            Encoding.UTF8.GetBytes($"<w:comments xmlns:w=\"{TestDocs.WNs}\" xmlns:w14=\"{w14}\">{comments}</w:comments>"));
        string entries = string.Concat(Enumerable.Range(0, count).Select(i =>
        {
            string parent = i > 0 || ring ? $" w15:paraIdParent=\"{(i > 0 ? i : count):X8}\"" : string.Empty;
            return $"<w15:commentEx w15:paraId=\"{i + 1:X8}\"{parent}/>";
        }));
        p.AddPart("/word/commentsExtended.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
            Encoding.UTF8.GetBytes($"<w15:commentsEx xmlns:w15=\"{w15}\">{entries}</w15:commentsEx>"));
        p.SetRelationships("/word/document.xml",
        [
            new Relationship("rId1", RelType + "comments", "comments.xml"),
            new Relationship("rId2", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", "commentsExtended.xml"),
        ]);
        return Document.FromPackage(p);
    }

    private static string Chain(string kind, int length) =>
        string.Join(' ', Enumerable.Range(1, length - 1).Select(i => $"{kind}{i}>{kind}{i + 1}"));

    private static string Save(Document d, OfficeFormat format)
    {
        var output = new MemoryStream();
        d.SaveAs(output, format);
        return Encoding.UTF8.GetString(output.ToArray());
    }

    private static string Reference(string story) =>
        $"<w:r><w:{story[0] switch { 'f' => "footnote", 'e' => "endnote", _ => "comment" }}Reference w:id=\"{story[1..]}\"/></w:r>";

    // The body (or a header) refers to the first story named; every story holds its own name and the references the edges give it.
    private static Document Stories(string edges, bool header = false)
    {
        var stories = new Dictionary<string, StringBuilder>();
        StringBuilder Story(string name) => stories.TryGetValue(name, out StringBuilder? s) ? s : stories[name] = new StringBuilder();
        string first = edges[..edges.IndexOf('>')];
        foreach (string edge in edges.Split(' '))
        {
            string[] ends = edge.Split('>');
            Story(ends[1]);
            Story(ends[0]).Append(Reference(ends[1]));
        }

        string start = "<w:p><w:r><w:t>body</w:t></w:r>" + Reference(first) + "</w:p>";
        InMemoryPackage p = TestDocs.Package(header
            ? "<w:p><w:r><w:t>body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type=\"default\" r:id=\"rIdH\"/></w:sectPr>"
            : start);
        var rels = new List<Relationship>();
        void Add(string part, string root, string inner)
        {
            p.AddPart($"/word/{part}.xml", $"application/vnd.openxmlformats-officedocument.wordprocessingml.{part.TrimEnd('1')}+xml",
                Encoding.UTF8.GetBytes($"<w:{root} xmlns:w=\"{TestDocs.WNs}\">{inner}</w:{root}>"));
            rels.Add(new Relationship(root == "hdr" ? "rIdH" : "rId" + part, RelType + part.TrimEnd('1'), part + ".xml"));
        }

        if (header)
        {
            Add("header1", "hdr", start);
        }

        foreach ((char kind, string element) in (ReadOnlySpan<(char, string)>)[('f', "footnote"), ('e', "endnote"), ('c', "comment")])
        {
            string inner = string.Concat(stories.Where(s => s.Key[0] == kind).Select(s =>
                $"<w:{element} w:id=\"{s.Key[1..]}\"><w:p><w:r><w:t>text of {s.Key}</w:t></w:r>{s.Value}</w:p></w:{element}>"));
            if (inner.Length > 0)
            {
                Add(element + "s", element + "s", inner);
            }
        }

        p.SetRelationships("/word/document.xml", rels);
        return Document.FromPackage(p);
    }
}
