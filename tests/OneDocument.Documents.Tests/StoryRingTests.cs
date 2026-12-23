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
