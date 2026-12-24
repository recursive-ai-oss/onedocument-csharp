using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// Removes matches from every part of an OPC package (and, recursively, from packages embedded in it).
internal static class PackageRedactor
{
    internal const string ThumbnailType = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";

    public static void Run(OpcPackage package, RedactionContext ctx, string prefix, int depth)
    {
        if (depth > ctx.Limits.MaxRecursionDepth)
        {
            ctx.Report.Gap("redaction.depth", prefix, "Embedded packages nest deeper than the recursion limit; the innermost one was not searched.");
            return;
        }

        if (depth > 0)
        {
            // The outermost package was checked before anything was done to it.
            FieldNesting.Check(package, ctx.Limits, prefix);
        }

        if (ctx.Plan.Options.DropThumbnails)
        {
            DropThumbnails(package, ctx, prefix);
        }

        HiddenStyles hidden = StylesThatHide(package, ctx);
        var changedPackages = new List<string>();
        foreach (IPackagePart part in package.Parts.ToArray())
        {
            if (Part(package, part, hidden, ctx, prefix, depth))
            {
                changedPackages.Add(part.Name);
            }
        }

        PackageRepair.Run(package, ctx, prefix);
        ObjectPreviews(package, changedPackages, ctx, prefix);

        Relationships(package, ctx, prefix);
        foreach (IPackagePart part in package.Parts)
        {
            if (ctx.FindSpans(part.Name, prefix + part.Name, [], literalOnly: true))
            {
                ctx.Report.Gap("redaction.part-name", prefix + part.Name, "A part name contains a match; names are not rewritten.");
            }
        }
    }

    // A WordprocessingML styles part (the main document's, a glossary's, the one with effects).
    internal static bool IsStylesPart(string name, string contentType) =>
        name.EndsWith("styles.xml", StringComparison.OrdinalIgnoreCase) || name.EndsWith("stylesWithEffects.xml", StringComparison.OrdinalIgnoreCase)
        || contentType.EndsWith("styles+xml", StringComparison.OrdinalIgnoreCase) || contentType.EndsWith("stylesWithEffects+xml", StringComparison.OrdinalIgnoreCase);

    private static HiddenStyles StylesThatHide(OpcPackage package, RedactionContext ctx)
    {
        var hidden = new HiddenStyles();
        foreach (IPackagePart part in package.Parts)
        {
            if (IsStylesPart(part.Name, part.ContentType)
                && MarkupDocument.TryParse(part.GetBytes().ToArray(), out MarkupDocument? doc, new OpenContext(ctx.Limits), part.Name) && doc is not null
                && !doc.Root.IsNull && Ns.Classify(doc.Root.NamespaceUriBytes) == NsKind.Wml)
            {
                hidden.Add(doc.Root);
            }

            hidden.DrawingCapitals |= SetsCapitals(part.GetBytes().Span);
        }

        return hidden;
    }

    // ECMA-376 Part 1 §20.1.10.79: the cap attribute of DrawingML run properties.
    internal static bool SetsCapitals(ReadOnlySpan<byte> part) =>
        part.IndexOf("cap=\"all\""u8) >= 0 || part.IndexOf("cap=\"small\""u8) >= 0 || part.IndexOf("cap='all'"u8) >= 0 || part.IndexOf("cap='small'"u8) >= 0;

    private static void DropThumbnails(OpcPackage package, RedactionContext ctx, string prefix)
    {
        IReadOnlyList<Relationship> rels = package.GetRelationships();
        if (rels.Any(static r => r.Type == ThumbnailType))
        {
            var keep = new List<Relationship>();
            foreach (Relationship r in rels)
            {
                if (r.Type == ThumbnailType)
                {
                    if (r.TargetMode == RelationshipTargetMode.Internal && OpcPackage.TryResolveTarget(null, r, out PartUri target))
                    {
                        package.RemovePart(target.ToString());
                    }

                    ctx.Report.Add("thumbnail", prefix + r.Target, 1);
                }
                else
                {
                    keep.Add(r);
                }
            }

            package.SetRelationships(null, keep);
        }

        // A part's own thumbnail shows that part as it was.
        foreach (IPackagePart owner in package.Parts.ToArray())
        {
            IReadOnlyList<Relationship> own = package.GetRelationships(owner.Name);
            if (!own.Any(static r => r.Type == ThumbnailType))
            {
                continue;
            }

            foreach (Relationship r in own.Where(static r => r.Type == ThumbnailType))
            {
                if (RedactionSupport.RelatedPart(package, owner.Name, r.Id) is { } target)
                {
                    package.RemovePart(target);
                }

                ctx.Report.Add("thumbnail", prefix + r.Target, 1);
            }

            package.SetRelationships(owner.Name, [.. own.Where(static r => r.Type != ThumbnailType)]);
        }

        // A preview image that nothing points to is still a picture of the first page.
        foreach (IPackagePart part in package.Parts.ToArray())
        {
            if (part.Name.StartsWith("/docProps/thumbnail", StringComparison.OrdinalIgnoreCase))
            {
                package.RemovePart(part.Name);
                ctx.Report.Add("thumbnail", prefix + part.Name, 1);
            }
        }
    }

    // True when the part is an embedded package in which something was removed.
    private static bool Part(OpcPackage package, IPackagePart part, HiddenStyles hidden, RedactionContext ctx, string prefix, int depth)
    {
        Nesting.Check();
        string location = prefix + part.Name;
        byte[] bytes = part.GetBytes().ToArray();
        if (bytes.Length == 0)
        {
            return false;
        }

        if (BinaryText.IsZip(bytes))
        {
            try
            {
                using var nested = OpcPackage.Open(new MemoryStream(bytes, writable: false), new OpenContext(ctx.Limits), leaveOpen: false);
                Run(nested, ctx, location + "!", depth + 1);
                bool modified = nested.IsModified;
                if (modified)
                {
                    using var output = new MemoryStream();
                    nested.WriteTo(output);
                    byte[] written = output.ToArray();
                    if (ZipMetadata.Clear(written) > 0)
                    {
                        ctx.Report.Add("zip-metadata", location, 1);
                    }

                    part.SetBytes(written);
                }
                else if (HeaderMatch(bytes, ctx, location))
                {
                    byte[] copy = (byte[])bytes.Clone();
                    ZipMetadata.Clear(copy);
                    part.SetBytes(copy);
                    ctx.Report.Add("zip-metadata", location, 1);
                }

                return modified;
            }
            // Running out of depth ends the redaction: the rest of the package would otherwise pass as searched.
            catch (OfficeException e) when (e is not OfficeLimitException { LimitName: nameof(OfficeLimits.MaxRecursionDepth) })
            {
                ctx.Report.Gap("redaction.embedded-package", location, "An embedded zip is not an OPC package; it was searched as raw bytes only.");
            }
        }

        if (LooksLikeXml(part, bytes) && MarkupDocument.TryParse(bytes, out MarkupDocument? doc, new OpenContext(ctx.Limits), part.Name) && doc is not null)
        {
            MarkupDocument stored = doc;
            if (SplitText.Join(doc.DocumentNode, (element, joined) => HoldsMatch(element, joined, ctx)))
            {
                bytes = doc.ToArray();
                part.SetBytes(bytes);
                doc = MarkupDocument.Parse(bytes, new OpenContext(ctx.Limits), part.Name);
            }

            var redactor = new XmlRedactor(ctx, hidden, location, Category(part.Name)) { Labels = prefix.Length == 0 ? ctx.LabelsFor(part.Name, stored, doc) : null };
            redactor.Run(doc);
            foreach (string id in redactor.StalePreviews)
            {
                StalePreview(package, part.Name, id, ctx, prefix);
            }

            if (doc.IsModified)
            {
                part.SetBytes(doc.ToArray());
            }

            return false;
        }

        if (IsXmlType(part.ContentType))
        {
            ctx.Report.Gap("redaction.part-not-xml", location, "The part is declared as XML but is not well-formed; it was searched as raw bytes only.");
        }

        if (PlainText.Is(part.ContentType) && PlainText.TryDecode(bytes, out string plain, out System.Text.Encoding encoding))
        {
            // Matched as characters, so a pattern or a name outside ASCII is found, and written back in the same encoding.
            int count = ctx.Apply(plain, false, location, out string redacted);
            if (count > 0)
            {
                part.SetBytes((byte[])[.. encoding.GetPreamble(), .. encoding.GetBytes(redacted)]);
                ctx.Report.Add("text", location, count);
            }

            return false;
        }

        Opaque(part, bytes, ctx, location);
        return false;
    }

    // Would the later passes find a match in this text, in any of the ways they decode it?
    private static bool HoldsMatch(MarkupNode element, string text, RedactionContext ctx)
    {
        if (ctx.Matches(text))
        {
            return true;
        }

        if (OoxmlText.IsSmlNode(element))
        {
            string decoded = EncodedText.DecodeX(text);
            if (ctx.Matches(decoded) || (ReadingCheck.IsHeaderOrFooter(element) && ctx.Matches(ReadingCheck.WithoutCodes(decoded))))
            {
                return true;
            }
        }

        return EncodedText.TryDecodeBase64(text, out byte[] bytes)
            && ctx.Plan.Matches.Any(m => !m.IsRegex && BinaryText.Holds(bytes, m.PatternText));
    }

    // The relationship ids of the pictures referred to inside an element.
    public static IEnumerable<string> PictureIds(MarkupNode element)
    {
        foreach (MarkupNode e in RedactionSupport.Descendants(element))
        {
            if (e.LocalNameString is "blip" or "imagedata" or "objectPr" && (RedactionSupport.Attr(e, "embed") ?? RedactionSupport.Attr(e, "id")) is { } id)
            {
                yield return id;
            }
        }
    }

    private static void StalePreview(OpcPackage package, string owner, string id, RedactionContext ctx, string prefix)
    {
        if (RedactionSupport.RelatedPart(package, owner, id) is { } picture)
        {
            ctx.Report.Unchecked("redaction.unchecked", prefix + picture, "A picture that may show content as it was before matches were removed (used by " + owner + ").");
        }
    }

    // An embedded object is drawn by a picture of its content; when matches were removed from the content, the picture still shows them.
    private static void ObjectPreviews(OpcPackage package, List<string> changed, RedactionContext ctx, string prefix)
    {
        if (changed.Count == 0)
        {
            return;
        }

        foreach (IPackagePart owner in package.Parts.ToArray())
        {
            var ids = package.GetRelationships(owner.Name)
                .Where(r => r.TargetMode == RelationshipTargetMode.Internal && RedactionSupport.RelatedPart(package, owner.Name, r.Id) is { } target && changed.Contains(target, StringComparer.OrdinalIgnoreCase))
                .Select(static r => r.Id).ToHashSet(StringComparer.Ordinal);
            if (ids.Count == 0 || !MarkupDocument.TryParse(owner.GetBytes(), out MarkupDocument? doc, new OpenContext(ctx.Limits), owner.Name) || doc is null)
            {
                continue;
            }

            foreach (MarkupNode user in RedactionSupport.Descendants(doc.Root).Where(e => RedactionSupport.Attr(e, "id") is { } v && ids.Contains(v)).ToArray())
            {
                for (MarkupNode n = user; !n.IsNull; n = n.Parent)
                {
                    if (n.LocalNameString is "object" or "graphicFrame" or "oleObject")
                    {
                        foreach (string picture in PictureIds(n))
                        {
                            StalePreview(package, owner.Name, picture, ctx, prefix);
                        }

                        break;
                    }
                }
            }
        }
    }

    // Does a comment, an extra field or a name in the zip headers of a nested package hold a literal match?
    private static bool HeaderMatch(byte[] zip, RedactionContext ctx, string location)
    {
        foreach (ZipMetadata.Region r in ZipMetadata.Regions(zip))
        {
            // On a copy: this only asks whether anything matches.
            if (BinaryText.Redact(zip.AsSpan(r.Start, r.Length).ToArray(), ctx, false, location) > 0)
            {
                return true;
            }
        }

        return false;
    }

    private static void Opaque(IPackagePart part, byte[] bytes, RedactionContext ctx, string location)
    {
        bool image = IsImagePart(part.Name, part.ContentType);
        int n = 0;
        if (image && PngChunks.RemoveMatching(bytes, ctx, out byte[]? trimmed, out int dropped))
        {
            // A text chunk with a match is dropped whole, which keeps the other chunks and their checksums valid; the text can be compressed.
            bytes = trimmed!;
            n += dropped;
        }

        n += BinaryText.Redact(bytes, ctx, image, location);

        // Streams of a compound file are searched as the reader sees them: a string across two sectors that are not neighbours is not a run of bytes in the file.
        if (CompoundFileMap.TryRead(bytes, out List<CompoundFileMap.StreamMap> streams))
        {
            foreach (CompoundFileMap.StreamMap stream in streams)
            {
                byte[] data = stream.Read(bytes);
                int k = BinaryText.Redact(data, ctx, false, location + "[" + stream.Path + "]");
                if (k > 0)
                {
                    stream.Write(bytes, data);
                    n += k;
                }
            }
        }

        if (n > 0)
        {
            part.SetBytes(bytes);
            ctx.Report.Add("binary-overwrite", location, n);
        }

        if (!image && !IsXmlType(part.ContentType))
        {
            ctx.Report.Gap("redaction.opaque-part", location, "Binary part (" + part.ContentType + "): searched as raw text only; compressed or encrypted content inside it cannot be searched.");
        }
    }

    // "openxmlformats" contains "xml", so the media type is checked by its suffix.
    internal static bool IsXmlType(string contentType) =>
        contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) || contentType.EndsWith("/xml", StringComparison.OrdinalIgnoreCase);

    internal static bool IsImagePart(string name, string contentType) =>
        contentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase) || BinaryText.IsImageName(name);

    private static bool LooksLikeXml(IPackagePart part, byte[] bytes)
    {
        if (IsXmlType(part.ContentType) || part.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || part.Name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        int i = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF ? 3 : 0;
        return i < bytes.Length && bytes[i] == (byte)'<' && !IsImagePart(part.Name, part.ContentType);
    }

    private static void Relationships(OpcPackage package, RedactionContext ctx, string prefix)
    {
        var owners = new List<string?> { null };
        foreach (IPackagePart p in package.Parts)
        {
            owners.Add(p.Name);
        }

        foreach (string? owner in owners)
        {
            IReadOnlyList<Relationship> rels = package.GetRelationships(owner);
            List<Relationship>? updated = null;
            int count = 0;
            for (int i = 0; i < rels.Count; i++)
            {
                Relationship r = rels[i];
                string location = prefix + (owner ?? "/") + " rel " + r.Id;
                if (r.TargetMode == RelationshipTargetMode.External)
                {
                    string target = r.Target;
                    int n = ctx.Apply(target, true, location, out string replaced);
                    if (n == 0)
                    {
                        // Decoded as far as it goes (a target can be encoded twice), then encoded the same number of times.
                        string unescaped = target;
                        int levels = 0;
                        while (levels < 4 && SafeUnescape(unescaped) is var next && next != unescaped)
                        {
                            unescaped = next;
                            levels++;
                        }

                        if (levels > 0 && ctx.Apply(unescaped, true, location, out string r2) > 0)
                        {
                            replaced = r2;
                            for (int level = 0; level < levels; level++)
                            {
                                replaced = Escape(replaced);
                            }

                            n = 1;
                        }
                    }

                    if (n > 0)
                    {
                        updated ??= [.. rels];
                        updated[i] = r with { Target = replaced };
                        count += n;
                    }
                }
                else if (ctx.FindSpans(r.Target, location, [], literalOnly: true))
                {
                    ctx.Report.Gap("redaction.part-name", location, "A relationship target (a part name) contains a match; names are not rewritten.");
                }
            }

            if (updated is not null)
            {
                package.SetRelationships(owner, updated);
                ctx.Report.Add("hyperlink-target", prefix + (owner ?? "/"), count);
            }
        }
    }

    private static string SafeUnescape(string s)
    {
        try
        {
            return Uri.UnescapeDataString(s);
        }
        catch (UriFormatException)
        {
            return s;
        }
    }

    private static string Escape(string s)
    {
        var sb = new StringBuilder();
        foreach (byte b in Encoding.UTF8.GetBytes(s))
        {
            char c = (char)b;
            if (b < 0x80 && (char.IsAsciiLetterOrDigit(c) || "-._~:/?#[]@!$&'()*+,;=".Contains(c, StringComparison.Ordinal)))
            {
                sb.Append(c);
            }
            else
            {
                sb.Append('%').Append(b.ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
            }
        }

        return sb.ToString();
    }

    // The kind of place a part holds, for the report (docs/redaction.md lists them).
    public static string Category(string partName)
    {
        string n = partName.ToLowerInvariant();
        return n switch
        {
            _ when n.StartsWith("/docprops/", StringComparison.Ordinal) => "properties",
            _ when n.Contains("/glossary/", StringComparison.Ordinal) => "glossary",
            _ when n.Contains("/comments", StringComparison.Ordinal) || n.Contains("threadedcomments", StringComparison.Ordinal) => "comments",
            _ when n.Contains("/footnotes", StringComparison.Ordinal) || n.Contains("/endnotes", StringComparison.Ordinal) => "notes",
            _ when n.Contains("/header", StringComparison.Ordinal) || n.Contains("/footer", StringComparison.Ordinal) => "headers-footers",
            _ when n.Contains("/charts/", StringComparison.Ordinal) => "chart",
            _ when n.Contains("/diagrams/", StringComparison.Ordinal) => "smartart",
            _ when n.Contains("/notesslides/", StringComparison.Ordinal) || n.Contains("/notesmasters/", StringComparison.Ordinal) => "speaker-notes",
            _ when n.Contains("/slidelayouts/", StringComparison.Ordinal) || n.Contains("/slidemasters/", StringComparison.Ordinal) => "layouts-masters",
            _ when n.Contains("/slides/", StringComparison.Ordinal) => "slide",
            _ when n.EndsWith("/sharedstrings.xml", StringComparison.Ordinal) => "shared-strings",
            _ when n.Contains("/worksheets/", StringComparison.Ordinal) || n.Contains("/chartsheets/", StringComparison.Ordinal) => "sheet",
            _ when n.Contains("pivot", StringComparison.Ordinal) => "pivot",
            _ when n.Contains("externallink", StringComparison.Ordinal) => "external-link-cache",
            _ when n.Contains("/customxml/", StringComparison.Ordinal) => "custom-xml",
            _ when n.EndsWith("/workbook.xml", StringComparison.Ordinal) => "workbook",
            _ when n.EndsWith("/document.xml", StringComparison.Ordinal) => "body",
            _ when n.Contains("/drawings/", StringComparison.Ordinal) => "drawing",
            _ => "other",
        };
    }
}
