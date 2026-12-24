using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Redaction;

internal static class Redactor
{
    public static OfficeFormat OutputFormat(OfficeFile file) => file.Format switch
    {
        OfficeFormat.Docx or OfficeFormat.Docm or OfficeFormat.Dotx or OfficeFormat.Dotm
            or OfficeFormat.Xlsx or OfficeFormat.Xlsm or OfficeFormat.Xltx or OfficeFormat.Xltm or OfficeFormat.Xlam
            or OfficeFormat.Pptx or OfficeFormat.Pptm or OfficeFormat.Potx or OfficeFormat.Potm or OfficeFormat.Ppsx or OfficeFormat.Ppsm or OfficeFormat.Ppam => file.Format,
        _ => file.Kind switch
        {
            OfficeKind.Document => OfficeFormat.Docx,
            OfficeKind.Workbook => OfficeFormat.Xlsx,
            OfficeKind.Presentation => OfficeFormat.Pptx,
            _ => throw new FormatNotAvailableException(file.Format, "redaction"),
        },
    };

    public static RedactionReport Run(OfficeFile file, RedactionPlan plan, Stream destination, Action<OpcPackage, RedactionPlan, RedactionReport> regions, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(plan);
        plan.Options ??= new RedactionOptions();
        OfficeFormat format = OutputFormat(file);
        var report = new RedactionReport { OutputFormat = format, Converted = format != file.Format };
        var ctx = new RedactionContext(plan, report, file.Limits);

        using var staged = new MemoryStream();
        file.SaveAs(staged, format, cancellationToken);
        staged.Position = 0;
        using (OpcPackage package = OpcPackage.Open(staged, new OpenContext(file.Limits), leaveOpen: true))
        {
            FieldNesting.Check(package, file.Limits, string.Empty);
        }

        staged.Position = 0;
        if (plan.Matches.Count > 0 && file.PrepareRedaction(staged.ToArray(), ctx, cancellationToken) is { } prepared)
        {
            staged.SetLength(0);
            staged.Write(prepared);
            staged.Position = 0;
        }

        byte[] output;
        var removed = new CheckTerms.Removed();
        using (OpcPackage package = OpcPackage.Open(staged, new OpenContext(file.Limits), leaveOpen: true))
        {
            if (plan.Regions.Count > 0)
            {
                byte[] before = Snapshot(package, cancellationToken);
                regions(package, plan, report);
                if (plan.Options.Verify)
                {
                    removed = RegionResidue.Check(before, Snapshot(package, cancellationToken), [.. plan.Regions], file.Limits, report);
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (plan.Matches.Count > 0)
            {
                using var current = new MemoryStream();
                package.WriteTo(current, cancellationToken);
                ctx.Labels = file.RedactionLabels(current.ToArray());
            }

            PackageRedactor.Run(package, ctx, string.Empty, 0);
            using var written = new MemoryStream();
            package.WriteTo(written, cancellationToken);
            output = written.ToArray();
        }

        // Untouched entries keep their zip comments and extra fields; those sit outside every part.
        if (ZipMetadata.Clear(output) is > 0 and int cleared)
        {
            report.Add("zip-metadata", "/", cleared);
        }

        if (plan.Options.Verify)
        {
            // Labels are found by where their paragraphs start, in the bytes being checked.
            ctx.Labels = plan.Matches.Count > 0 ? file.RedactionLabels(output) : null;
            new RedactionVerifier(ctx) { FormulasChecked = file.ChecksFormulas }.Verify(output);
            if (plan.Matches.Count > 0)
            {
                file.CheckRedaction(output, ctx, cancellationToken);
            }

            // A second look that shares nothing with the removal or the checks above; the file is verified only if it finds nothing too.
            FinalCheck.Run(output, [.. plan.Matches], removed, file.Limits, report, cancellationToken, file.CalculateForCheck);
        }

        destination.Write(output);
        return report;
    }

    private static byte[] Snapshot(OpcPackage package, CancellationToken cancellationToken)
    {
        using var buffer = new MemoryStream();
        package.WriteTo(buffer, cancellationToken);
        return buffer.ToArray();
    }

    public static RedactionReport Run(OfficeFile file, RedactionPlan plan, string outputPath, Action<OpcPackage, RedactionPlan, RedactionReport> regions, CancellationToken cancellationToken)
    {
        ArgumentException.ThrowIfNullOrEmpty(outputPath);
        if (file.FilePath is { } source && string.Equals(Path.GetFullPath(source), Path.GetFullPath(outputPath), StringComparison.Ordinal))
        {
            throw new ArgumentException("Redaction writes a new file; the output path is the source file.", nameof(outputPath));
        }

        RedactionReport? report = null;
        AtomicFile.Write(outputPath, stream => report = Run(file, plan, stream, regions, cancellationToken));
        return report!;
    }
}
