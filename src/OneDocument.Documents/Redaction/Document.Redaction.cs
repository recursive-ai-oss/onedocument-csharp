using RecursiveAI.OneDocument.TextExtraction;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Documents;

public sealed partial class Document
{
    /// <inheritdoc />
    protected override void RedactRegions(OpcPackage package, RedactionPlan plan, RedactionReport report) =>
        DocumentRegions.Apply(package, plan, report, Limits);

    internal override IListLabelSource? RedactionLabels(byte[] package)
    {
        try
        {
            using Document document = Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(package));
            return DocumentText.ListLabels(document);
        }
        catch (OfficeException e) when (e is not OfficeLimitException { LimitName: nameof(OfficeLimits.MaxRecursionDepth) })
        {
            // A part that cannot be read is reported by the check itself.
            return null;
        }
    }
}
