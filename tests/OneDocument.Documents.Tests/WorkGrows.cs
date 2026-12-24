using System.Text;

namespace RecursiveAI.OneDocument.Documents.Tests;

// Counts the memory traffic of one conversion, which grows with the square of a count when something is read again for each item.
internal static class WorkGrows
{
    // Written as RTF, which is short, and handed on as DOCX: a document saved in its own format is copied, not converted.
    public static Document Rtf(string rtf)
    {
        var docx = new MemoryStream();
        using (Document written = Document.Open(new MemoryStream(Encoding.ASCII.GetBytes(rtf))))
        {
            written.SaveAs(docx, OfficeFormat.Docx);
        }

        docx.Position = 0;
        return Document.Open(docx);
    }

    public static void InProportion(Func<int, Document> build, string to)
    {
        Convert(build(250), to); // loads what is loaded once
        long few = Convert(build(250), to);
        long many = Convert(build(2000), to);
        Assert.True(many < few * 16, $"8 times the items took {(double)many / few:0.0} times the memory traffic.");
    }

    private static long Convert(Document source, string to)
    {
        using (source)
        using (Document target = Document.Create())
        {
            var output = new MemoryStream();
            long before = GC.GetAllocatedBytesForCurrentThread();
            if (to == "append")
            {
                target.Append(source);
                target.SaveAs(output, OfficeFormat.Docx);
            }
            else
            {
                source.SaveAs(output, to switch { ".html" => OfficeFormat.Html, ".odt" => OfficeFormat.Odt, ".md" => OfficeFormat.Markdown, _ => OfficeFormat.Rtf });
            }

            return GC.GetAllocatedBytesForCurrentThread() - before;
        }
    }
}
