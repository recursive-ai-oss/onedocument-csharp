using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument;

// Replacing and redacting look at every field that is open around a piece of text, so fields nested without end cost time and memory with
// the square of the depth. Both ask first how deep a part nests them (ECMA-376 Part 1 §17.16.18: fldChar begin and end).
internal static class FieldNesting
{
    /// <summary>Checks every part of a package; <paramref name="prefix"/> goes before the part name in the location.</summary>
    public static void Check(IOpcPackage package, OfficeLimits limits, string prefix)
    {
        foreach (IPackagePart part in package.Parts)
        {
            if (!PackageRedactor.IsXmlType(part.ContentType))
            {
                continue;
            }

            // Names of elements are spelled out in the bytes, except in UTF-16, which holds zeros.
            byte[] bytes = part.GetBytes().ToArray();
            if ((bytes.AsSpan().IndexOf("fldChar"u8) >= 0 || bytes.AsSpan(0, Math.Min(bytes.Length, 4)).Contains((byte)0))
                && MarkupDocument.TryParse(bytes, out MarkupDocument? doc, new OpenContext(limits), part.Name) && doc is not null)
            {
                Check(doc, limits, prefix + part.Name);
            }
        }
    }

    /// <summary>Throws <see cref="OfficeLimitException"/> (MaxRecursionDepth) at the first field that stands deeper than the limit.</summary>
    public static void Check(MarkupDocument doc, OfficeLimits limits, string partName)
    {
        int open = 0;
        Walk(doc.DocumentNode);

        void Walk(MarkupNode parent)
        {
            Nesting.Check(limits);
            for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind != MarkupNodeKind.Element)
                {
                    continue;
                }

                if (c.LocalName.SequenceEqual("fldChar"u8) && Ns.Classify(c.NamespaceUriBytes) == NsKind.Wml)
                {
                    string? type = RedactionSupport.Attr(c, "fldCharType");
                    if (type == "begin")
                    {
                        OfficeLimitException.ThrowIfExceeded(nameof(OfficeLimits.MaxRecursionDepth), limits.MaxRecursionDepth, ++open, DefectLocation.InPart(partName, Math.Max(0, c.SourceStart)));
                    }
                    else if (type == "end" && open > 0)
                    {
                        open--;
                    }
                }

                Walk(c);
            }
        }
    }
}
