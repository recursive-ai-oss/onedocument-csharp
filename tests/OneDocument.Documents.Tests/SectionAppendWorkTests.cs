using System.Text;

namespace RecursiveAI.OneDocument.Documents.Tests;

// Each section with a header brings a part and a relationship to an appended document: adding one may not read the others.
public sealed class SectionAppendWorkTests
{
    [Fact]
    public void AppendingManySectionsWithHeadersTakesWorkInProportionToThem() => WorkGrows.InProportion(Sections, "append");

    private static Document Sections(int count)
    {
        var rtf = new StringBuilder("{\\rtf1\\ansi ");
        for (int i = 0; i < count; i++)
        {
            rtf.Append("{\\header h\\par}a\\sect\\sectd ");
        }

        return WorkGrows.Rtf(rtf.Append('}').ToString());
    }
}
