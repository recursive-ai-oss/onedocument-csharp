using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Presentations;

public sealed partial class Presentation
{
    /// <inheritdoc />
    protected override void RedactRegions(OpcPackage package, RedactionPlan plan, RedactionReport report) =>
        PresentationRegions.Apply(package, plan, report, Limits);

    internal override IListLabelSource? RedactionLabels(byte[] package)
    {
        try
        {
            using Presentation presentation = Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(package));
            return BulletLabels.Read(presentation);
        }
        catch (OfficeException e) when (e is not OfficeLimitException { LimitName: nameof(OfficeLimits.MaxRecursionDepth) })
        {
            // A part that cannot be read is reported by the check itself.
            return null;
        }
    }
}
