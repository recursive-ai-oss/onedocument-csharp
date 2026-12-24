using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Documents.Rtf;
using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Rtf;

namespace RecursiveAI.OneDocument.Documents;

public sealed partial class Document
{
    private byte[]? _rtfSource;
    private bool _rtfPristine;
    private IReadOnlyList<byte[]> _rtfPreserved = [];

    /// <summary>
    /// Gets what the last save or export could not carry (to RTF, HTML, Markdown or OpenDocument: drawing shapes, text boxes, charts, equations,
    /// headers and footers and the like). Every save starts it afresh. A file that needed a password to open reports
    /// <c>loss.password-protection</c> when it is written without one, in any format. Null when nothing has been written or the last save had nothing to report.
    /// </summary>
    public LossReport? ExportLoss { get; private set; }

    // RTF opened and saved without edits writes the bytes it was read from; any edit that reaches a part ends that.
    private void NoteEditsForRtf()
    {
        if (_rtfPristine && HasUncommittedChanges)
        {
            _rtfPristine = false;
        }
    }

    internal const int MaxRtfGroupDepth = 1000;

    // The reader behind Document.Open for RTF and the registry entry for the format.
    internal static Document OpenRtf(IByteSource source, OpenContext context, string? filePath, CancellationToken cancellationToken)
    {
        long length = source.Length;
        OfficeLimitException.ThrowIfExceeded(nameof(OfficeLimits.MaxPartSize), context.Limits.MaxPartSize, length, DefectLocation.InRecord(filePath ?? "rtf", 0));
        byte[] bytes = new byte[length];
        int read = 0;
        while (read < bytes.Length)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int n = source.Read(read, bytes.AsSpan(read));
            if (n <= 0)
            {
                break;
            }

            read += n;
        }

        if (read < bytes.Length)
        {
            bytes = bytes[..read];
        }

        string stream = filePath ?? "rtf";
        // The importer descends one level of calls per group, so a raised limit stops at what a thread's stack can carry.
        int maxDepth = Math.Min(context.Limits.MaxRecursionDepth, MaxRtfGroupDepth);
        try
        {
            var options = new RtfReaderOptions { MaxGroupDepth = maxDepth };
            RtfTree tree = RtfTree.Parse(bytes, options, (int)Math.Min(context.Limits.MaxRecordCount, int.MaxValue));
            if (System.Linq.Enumerable.FirstOrDefault(tree.Defects, d => d.Kind == RtfDefectKind.NestingLimitExceeded) is { Kind: RtfDefectKind.NestingLimitExceeded } deep)
            {
                throw new OfficeLimitException(nameof(OfficeLimits.MaxRecursionDepth), maxDepth, maxDepth + 1L, DefectLocation.InRecord(stream, deep.Offset));
            }

            RtfDefects.ReportTo(tree.Defects, context.Defects, stream);
            if (System.Linq.Enumerable.Any(tree.Defects, d => d.Kind == RtfDefectKind.NotRtf))
            {
                throw new OfficeFormatException(DefectKind.Structure, "rtf.not-rtf", "The content does not start with {\\rtf.", DefectLocation.InRecord(stream, 0));
            }

            var importer = new RtfImporter(tree, context, cancellationToken);
            importer.Run();
            OpcPackage package = importer.BuildPackage();
            try
            {
                var doc = new Document(package, context, "/word/document.xml", ownsPackage: true, OfficeFormat.Rtf, filePath)
                {
                    _rtfSource = bytes,
                    _rtfPristine = true,
                    _rtfPreserved = importer.Preserved,
                    ImportLoss = importer.Loss,
                };
                return doc;
            }
            catch
            {
                package.Dispose();
                throw;
            }
        }
        catch (InsufficientExecutionStackException ex)
        {
            // A thread with a small stack reaches its end before the limit does.
            throw new OfficeLimitException(nameof(OfficeLimits.MaxRecursionDepth), maxDepth, -1, DefectLocation.InRecord(stream, 0), ex);
        }
        catch (Exception ex) when (ex is not (OfficeException or OperationCanceledException))
        {
            // Reading must not fail with anything but a typed error, whatever the bytes held.
            throw new OfficeFormatException(DefectKind.Record, "rtf.damaged", "The RTF could not be read: " + ex.GetType().Name + ".", DefectLocation.InRecord(stream, 0), ex);
        }
        finally
        {
            source.Dispose();
        }
    }

    // The writer behind SaveAs(.., OfficeFormat.Rtf).
    internal void WriteRtf(Stream destination, CancellationToken cancellationToken)
    {
        CommitChanges();
        var loss = new LossReport();
        if (_rtfPristine && _rtfSource is not null)
        {
            // RTF read and saved without an edit: the file it was read from, byte for byte.
            destination.Write(_rtfSource);
            ExportLoss = loss;
            return;
        }

        RtfExporter.Write(this, destination, loss, _rtfPreserved, cancellationToken);
        ExportLoss = loss;
    }
}
