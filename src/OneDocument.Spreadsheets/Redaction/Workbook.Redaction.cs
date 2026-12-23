using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Spreadsheets;

public sealed partial class Workbook
{
    /// <inheritdoc />
    protected override void RedactRegions(OpcPackage package, RedactionPlan plan, RedactionReport report) =>
        SpreadsheetRegions.Apply(package, plan, report, Limits);

    internal override bool ChecksFormulas => true;

    internal override Redaction.Check.CheckCalculation CalculateForCheck(byte[] output, CancellationToken cancellationToken) =>
        FinalCheckFormulas.Run(output, Limits, cancellationToken);

    internal override byte[]? PrepareRedaction(byte[] staged, RedactionContext context, CancellationToken cancellationToken)
    {
        try
        {
            return FormulaRedaction.Prepare(staged, context, cancellationToken);
        }
        catch (Exception e) when (e is OfficeException or InvalidOperationException or NotSupportedException or ArgumentException)
        {
            context.Report.Unchecked("redaction.unchecked", "/", "The workbook's formulas could not be replaced (" + e.GetType().Name + ").");
            return null;
        }
    }

    internal override void CheckRedaction(byte[] output, RedactionContext context, CancellationToken cancellationToken)
    {
        try
        {
            FormulaRedaction.Check(output, context, cancellationToken);
        }
        catch (Exception e) when (e is OfficeException or InvalidOperationException or NotSupportedException or ArgumentException)
        {
            context.Report.Unchecked("redaction.unchecked", "/", "The workbook's formulas could not be calculated (" + e.GetType().Name + ").");
        }
    }
}
