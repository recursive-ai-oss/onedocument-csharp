using System.Linq;
using System.Text;
using RecursiveAI.OneArchive;
using RecursiveAI.OneArchive.Zip;
using RecursiveAI.OneCompress;
using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Rtf;
using RecursiveAI.OneDocument.TextExtraction;
using RecursiveAI.OneDocument.Vba;

namespace RecursiveAI.OneDocument.Redaction;

// Re-opens the written file and looks for any match in every zip entry (parts, relationships, content types and entries that are not
// parts), reading what a reader would: decoded text nodes, attribute values, paragraph text across runs, comments, raw bytes, printable
// runs of binary parts and the contents of embedded packages.
internal sealed partial class RedactionVerifier
{
    // The values of the XML part being read that belong to the format.
    private List<string> _formatValues = [];

    private readonly RedactionContext _ctx;
    private ReadingCheck? _readings;

    public RedactionVerifier(RedactionContext ctx) => _ctx = ctx;

    // The caller calculates the formulas of the outermost workbook, so they are not reported here.
    public bool FormulasChecked { get; init; }

    public void Verify(byte[] output)
    {
        _ctx.Report.VerificationRan = true;
        _readings = new ReadingCheck(_ctx, text => Survivor(text));
        ScanZip(output, string.Empty, 0);
    }

    private void ScanZip(byte[] bytes, string prefix, int depth)
    {
        if (depth > _ctx.Limits.MaxRecursionDepth)
        {
            Unread("redaction.depth", prefix, "Embedded packages nest deeper than the recursion limit and were not verified.");
            return;
        }

        // Comments, extra fields and names in the zip headers are outside every entry.
        foreach (ZipMetadata.Region region in ZipMetadata.Regions(bytes))
        {
            RawLiteral(bytes.AsSpan(region.Start, region.Length).ToArray(), prefix + "(" + region.What + ")", xml: false);
        }

        // Content types say which entries are pictures; a zip that is not a package has none.
        _ = OpcPackage.TryOpen(ByteSource.FromMemory(bytes), out OpcPackage? typed, new OpenContext(_ctx.Limits));
        using OpcPackage? typedScope = typed;
        if (typed is not null && _ctx.Plan.Matches.Count > 0)
        {
            Package(typed, prefix, depth);
        }

        foreach (IPackagePart part in typed?.Parts ?? [])
        {
            if (PackageRedactor.IsStylesPart(part.Name, part.ContentType)
                && MarkupDocument.TryParse(part.GetBytes().ToArray(), out MarkupDocument? styles, new OpenContext(_ctx.Limits), part.Name) && styles is not null
                && !styles.Root.IsNull && Ns.Classify(styles.Root.NamespaceUriBytes) == NsKind.Wml)
            {
                _readings!.AddStyles(styles.Root);
            }

            _readings!.DrawingCapitals |= PackageRedactor.SetsCapitals(part.GetBytes().Span);
        }

        try
        {
            var options = new ZipReaderOptions { Limits = _ctx.Limits.ToArchiveLimits() };
            using var reader = new ZipReader(new MemoryStream(bytes, writable: false), options, leaveOpen: false);
            while (reader.GetNextEntry() is { } entry)
            {
                string location = prefix + entry.Name;
                Name(entry.Name, location);
                if (entry.Kind == ArchiveEntryKind.Directory)
                {
                    continue;
                }

                using var ms = new MemoryStream();
                using (Stream s = reader.OpenEntryStream())
                {
                    s.CopyTo(ms);
                }

                if (ms.Length > _ctx.Limits.MaxPartSize)
                {
                    throw new OfficeLimitException(nameof(OfficeLimits.MaxPartSize), _ctx.Limits.MaxPartSize, ms.Length);
                }

                string? contentType = typed?.FindPart("/" + entry.Name)?.ContentType;
                bool image = (contentType is not null && PackageRedactor.IsImagePart(entry.Name, contentType)) || BinaryText.IsImageName(entry.Name);
                byte[] content = ms.ToArray();
                bool read = Entry(content, location, depth, image);
                // A zip that is not a package (a packed file in an embedded object) says nothing about its entries; a text file is known by its name.
                string type = string.IsNullOrEmpty(contentType) && depth > 0 && Path.GetExtension(entry.Name).ToUpperInvariant() is ".TXT" or ".CSV" or ".TSV" or ".LOG"
                    ? "text/plain" : contentType ?? string.Empty;
                bool media = type.StartsWith("audio/", StringComparison.OrdinalIgnoreCase) || type.StartsWith("video/", StringComparison.OrdinalIgnoreCase);
                if (content.Length > 0 && !read && (image || media))
                {
                    Picture(content, typed, "/" + entry.Name, location, image);
                }
                else if (!read && PlainText.Is(type))
                {
                    if (PlainText.TryDecode(content, out string plain, out _))
                    {
                        Report(Survivor(plain), location, "text");
                        if (PlainText.IsCaptions(type))
                        {
                            Captions(plain, location);
                        }
                    }
                    else
                    {
                        Unread("redaction.unchecked", location, "The text is in an encoding that is not recorded, so it cannot be read.");
                    }
                }
                else if (content.Length > 0 && !CanRead(read, entry.Name, contentType, image) && !TooShort(content) && !OleObject(content, location, depth))
                {
                    Unread("redaction.unchecked", location, "The verification cannot read this content the way a reader of it would, so it may still hold a match.");
                }
            }
        }
        catch (CompressionException ex)
        {
            throw ArchiveErrors.Translate(ex);
        }
    }

    // What a reader sees of a package beyond its text: thumbnails, chart values as formatted, fields it would update and, in a workbook
    // that is not calculated, cell formats and formulas.
    private void Package(OpcPackage package, string prefix, int depth)
    {
        foreach (string? owner in package.Parts.Select(static p => (string?)p.Name).Prepend(null))
        {
            if (package.GetRelationships(owner).Any(static r => r.Type == PackageRedactor.ThumbnailType))
            {
                Unread("redaction.unchecked", prefix + (owner ?? "/"), "A thumbnail remains; it shows the content as it was.");
            }
        }

        var strings = new List<string>();
        var formats = new List<string>();
        var sheets = new List<(string Name, MarkupNode Root)>();
        var differential = new HashSet<string>(StringComparer.Ordinal);
        foreach (IPackagePart part in package.Parts)
        {
            if (part.Name.StartsWith("/docProps/thumbnail", StringComparison.OrdinalIgnoreCase))
            {
                Unread("redaction.unchecked", prefix + part.Name, "A thumbnail remains; it shows the content as it was.");
            }

            if (!PackageRedactor.IsXmlType(part.ContentType) || !MarkupDocument.TryParse(part.GetBytes().ToArray(), out MarkupDocument? doc, new OpenContext(_ctx.Limits), part.Name) || doc is null || doc.Root.IsNull)
            {
                continue;
            }

            MarkupNode root = doc.Root;
            string location = prefix + part.Name;
            NsKind kind = Ns.Classify(root.NamespaceUriBytes);
            if (kind == NsKind.Wml)
            {
                foreach (string type in FieldText.Unchecked(doc.DocumentNode, _ctx.Plan))
                {
                    Unread("redaction.unchecked", location + " (" + type + " field)", "A field that puts its result together when it is updated; it is not calculated here.");
                }
            }
            else if (root.LocalNameString == "chartSpace")
            {
                List<string> codes = ShownValues.ChartCodes(root);
                foreach (MarkupNode cache in RedactionSupport.Descendants(root).Where(ShownValues.IsChartCache))
                {
                    foreach ((MarkupNode _, string shown) in ShownValues.ChartPoints(cache, codes, _ctx.Matches))
                    {
                        Report(Survivor(shown), location, "formatted value");
                    }
                }
            }
            else if (kind == NsKind.Sml && root.LocalNameString == "styleSheet")
            {
                formats = ShownValues.CellFormats(root);
                differential.UnionWith(ShownValues.DifferentialCodes(root));
            }
            else if (kind == NsKind.Sml && root.LocalNameString == "sst")
            {
                strings = [.. RedactionSupport.Descendants(root).Where(static e => e.LocalNameString == "si").Select(static si => string.Concat(RedactionSupport.Descendants(si).Where(static t => t.LocalNameString == "t").Select(static t => t.InnerText)))];
            }
            else if (kind == NsKind.Sml && root.LocalNameString == "worksheet")
            {
                sheets.Add((location, root));
                differential.UnionWith(ShownValues.DifferentialCodes(root));
            }
        }

        if (depth == 0 && FormulasChecked)
        {
            return;
        }

        foreach ((string location, MarkupNode root) in sheets)
        {
            foreach (string shown in ShownValues.CellTexts(root, formats, strings, differential, _ctx.Matches))
            {
                Report(Survivor(shown), location, "formatted value");
            }

            MarkupNode formula = RedactionSupport.Descendants(root).FirstOrDefault(static e => e.LocalNameString == "f" && e.Parent.LocalNameString == "c");
            if (!formula.IsNull)
            {
                Unread("redaction.unchecked", location + " " + RedactionSupport.Attr(formula.Parent, "r"), "A formula of an embedded workbook (the first of the sheet) is not calculated here.");
            }
        }
    }

    // A picture, sound or video: what it shows or says is not read, and the report says so. Text it holds is searched, or it is not verified.
    private void Picture(byte[] bytes, OpcPackage? package, string name, string location, bool image)
    {
        string usedBy = package is null ? string.Empty : string.Join(", ", package.Parts.Where(p => package.GetRelationships(p.Name)
            .Any(r => r.TargetMode == RelationshipTargetMode.Internal && string.Equals(RedactionSupport.RelatedPart(package, p.Name, r.Id), name, StringComparison.OrdinalIgnoreCase))).Select(static p => p.Name));
        string where = usedBy.Length == 0 ? "used by no part" : "used by " + usedBy;
        var drawn = new List<string>();
        Pictures.Content content = image ? Pictures.Inspect(bytes, _ctx.Limits.MaxPartSize, drawn) : Pictures.Content.None;

        Drawn(drawn, location);
        // With regions alone there is nothing to search for, and every picture is only listed as not read.
        if (content != Pictures.Content.None && _ctx.Plan.Matches.Count > 0)
        {
            Unread("redaction.unchecked", location, (content == Pictures.Content.Text ? "A vector picture with text records that cannot be read back as characters" : "A picture in a form that is not searched for text") + " (" + where + ").");
            return;
        }

        if (image)
        {
            foreach (string text in Pictures.Metadata(bytes))
            {
                Report(Survivor(text), location, "metadata");
            }
        }

        _ctx.Report.Gap("redaction.not-read", location, "Text inside pictures, audio and video is not checked (" + where + ").");
    }

    // Content that may hold a match and was not checked; with regions alone there is nothing to look for.
    private void Unread(string code, string location, string message)
    {
        if (_ctx.Plan.Matches.Count > 0)
        {
            _ctx.Report.Unchecked(code, location, message);
        }
    }

    // Whether searching an entry as above finds what a reader of it could: XML that parses, packages (their entries are checked one by one),
    // and the binary kinds that hold no document text or hold it as plain strings. Everything else (embedded objects, imported HTML or RTF,
    // unknown binary data) stores text in ways the search does not follow.
    private static bool CanRead(bool read, string name, string? contentType, bool image)
    {
        string type = contentType ?? string.Empty;
        if (type.Contains("html", StringComparison.OrdinalIgnoreCase) || type.Contains("rtf", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        // Plain text is read, or refused, where it is searched.
        return read || type.StartsWith("font/", StringComparison.OrdinalIgnoreCase) || type.Contains("font", StringComparison.OrdinalIgnoreCase) && !PackageRedactor.IsXmlType(type)
            || type.EndsWith(".printerSettings", StringComparison.OrdinalIgnoreCase) || type.Contains("vbaProject", StringComparison.OrdinalIgnoreCase)
            || type.EndsWith("ms-office.activeX", StringComparison.OrdinalIgnoreCase) || type.Equals("text/plain", StringComparison.OrdinalIgnoreCase)
            || name == "mimetype";
    }

    private void Name(string name, string location)
    {
        int hit = Survivor(name, literalOnly: true);
        if (hit >= 0)
        {
            _ctx.Report.Survivor(location + " (name)", hit);
        }
    }

    // True when the entry was read as XML or as a package; otherwise only its bytes were searched.
    private bool Entry(byte[] bytes, string location, int depth, bool image)
    {
        Nesting.Check();
        if (bytes.Length == 0)
        {
            return true;
        }

        if (BinaryText.IsZip(bytes))
        {
            try
            {
                ScanZip(bytes, location + "!", depth + 1);
                return true;
            }
            catch (OfficeFormatException)
            {
                Unread("redaction.unchecked", location, "An embedded zip could not be read and was searched as raw bytes only.");
                // Not a readable zip after all: searched as raw bytes below, as the redaction did.
            }
        }

        if (MarkupDocument.TryParse(bytes, out MarkupDocument? doc, new OpenContext(_ctx.Limits), location) && doc is not null)
        {
            List<string> outer = _formatValues;
            _formatValues = [];
            Xml(doc, location);
            RawLiteral(bytes, location, xml: true);
            _formatValues = outer;
            return true;
        }

        RawLiteral(bytes, location, xml: false);
        foreach (BinaryText.Run run in BinaryText.Runs(bytes, image ? BinaryText.ImageMinimumRun : 4))
        {
            int hit = Survivor(run.Text, false, image ? BinaryText.ImageMinimumMatch : 0);
            if (hit >= 0)
            {
                _ctx.Report.Survivor(location + " (raw)", hit);
            }
        }

        if (!image)
        {
            TextForms(bytes, location);
        }

        CompoundStreams(bytes, location, depth);
        Deflated(bytes, location, depth, image);
        return false;
    }

    // Text parts that are not XML (an included HTML page, a mail archive, RTF) store characters as references, escapes or quoted-printable;
    // the secret is read after the reader decodes them.
    private void TextForms(byte[] bytes, string location)
    {
        // Only parts that are text: decoding the bytes of a movie as text finds words that are not there.
        if (bytes.Length < 4 || BinaryText.IsZip(bytes) || CompoundFileMap.IsCompoundFile(bytes) || !EncodedText.LooksLikeText(bytes))
        {
            return;
        }

        if (bytes.Length >= 5 && bytes[0] == (byte)'{' && bytes[1] == (byte)'\\' && bytes[2] == (byte)'r' && bytes[3] == (byte)'t' && bytes[4] == (byte)'f')
        {
            var options = new RtfHtmlOptions { MaxGroupDepth = Math.Min(_ctx.Limits.MaxRecursionDepth, RtfReaderOptions.DefaultMaxGroupDepth) };
            RtfHtmlResult rtf = RtfHtmlConverter.Convert(bytes, options);
            if (rtf.Defects.Any(static d => d.Kind == RtfDefectKind.NestingLimitExceeded))
            {
                Unread("redaction.depth", location, "RTF groups nest deeper than the recursion limit; the text beyond it was not verified.");
            }

            Report(Survivor(rtf.Text), location, "rtf text");
            return;
        }

        string text = Encoding.UTF8.GetString(bytes);
        if (text.Contains('&', StringComparison.Ordinal))
        {
            Report(Survivor(System.Net.WebUtility.HtmlDecode(text)), location, "html text");
        }

        if (text.Contains('=', StringComparison.Ordinal))
        {
            Report(Survivor(DecodeQuotedPrintable(text)), location, "quoted-printable text");
        }
    }

    // RFC 2045 §6.7: =XX is a byte, and = at the end of a line joins it to the next.
    private static string DecodeQuotedPrintable(string text)
    {
        var bytes = new List<byte>(text.Length);
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] == '=' && i + 2 < text.Length && char.IsAsciiHexDigit(text[i + 1]) && char.IsAsciiHexDigit(text[i + 2]))
            {
                bytes.Add(Convert.ToByte(text.Substring(i + 1, 2), 16));
                i += 2;
            }
            else if (text[i] == '=' && i + 1 < text.Length && text[i + 1] is '\r' or '\n')
            {
                i += i + 2 < text.Length && text[i + 1] == '\r' && text[i + 2] == '\n' ? 2 : 1;
            }
            else
            {
                bytes.AddRange(Encoding.UTF8.GetBytes(text[i].ToString()));
            }
        }

        return Encoding.UTF8.GetString([.. bytes]);
    }

    private const int MaxCandidates = 2000;

    // A compound file's streams as the reader sees them (a string across sectors that are not neighbours), what a macro project holds once its
    // source is decompressed, and packages stored inside a stream.
    private void CompoundStreams(byte[] bytes, string location, int depth)
    {
        if (!CompoundFileMap.TryRead(bytes, out List<CompoundFileMap.StreamMap> streams))
        {
            return;
        }

        foreach (CompoundFileMap.StreamMap stream in streams)
        {
            string at = location + "[" + stream.Path + "]";
            byte[] data = stream.Read(bytes);
            Entry(data, at, depth + 1, false);
            int tried = 0;
            for (int i = 0; i + 3 < data.Length && tried < MaxCandidates; i++)
            {
                // [MS-OVBA] 2.4.1.1: a compressed container starts with 0x01 and chunk headers whose signature bits are 0b011.
                if (data[i] == 1 && (data[i + 2] & 0x70) == 0x30)
                {
                    tried++;
                    if (VbaCompression.TryDecompress(data.AsSpan(i), _ctx.Limits.MaxPartSize, out byte[] source, out _) && source.Length > 0)
                    {
                        Entry(source, at + "[macro source]", depth + 1, false);
                    }
                }
            }

            int pk = data.Length > 1 ? data.AsSpan(1).IndexOf(new byte[] { 0x50, 0x4B, 0x03, 0x04 }) : -1;
            if (pk >= 0 && !BinaryText.IsZip(data))
            {
                try
                {
                    ScanZip(data.AsSpan(pk + 1).ToArray(), at + "!", depth + 1);
                }
                catch (OfficeException e) when (e is not OfficeLimitException { LimitName: nameof(OfficeLimits.MaxRecursionDepth) })
                {
                    // Not a package after all; its bytes were searched above.
                }
            }
        }
    }

    // Deflated data inside a binary entry (a gzip file, a text chunk in a picture, an object header) is read as the reader would after inflating it.
    private void Deflated(byte[] bytes, string location, int depth, bool image)
    {
        if (bytes.Length > 20 && bytes[0] == 0x1F && bytes[1] == 0x8B)
        {
            Inflated(() => new System.IO.Compression.GZipStream(new MemoryStream(bytes), System.IO.Compression.CompressionMode.Decompress), location + "[gzip]", depth, image);
        }

        int tried = 0;
        for (int i = 0; i + 8 < bytes.Length && tried < MaxCandidates; i++)
        {
            // RFC 1950: CMF 0x78 (deflate, 32K window) and a header checksum that makes CMF*256+FLG a multiple of 31.
            if (bytes[i] == 0x78 && bytes[i + 1] is 0x01 or 0x5E or 0x9C or 0xDA && ((bytes[i] << 8) | bytes[i + 1]) % 31 == 0)
            {
                tried++;
                int at = i;
                Inflated(() => new System.IO.Compression.ZLibStream(new MemoryStream(bytes, at, bytes.Length - at), System.IO.Compression.CompressionMode.Decompress), location + "[deflate@" + at + "]", depth, image);
            }
        }
    }

    private void Inflated(Func<Stream> open, string location, int depth, bool image)
    {
        byte[] inflated;
        try
        {
            using Stream z = open();
            using var ms = new MemoryStream();
            var buffer = new byte[8192];
            int n;
            while ((n = z.Read(buffer, 0, buffer.Length)) > 0)
            {
                ms.Write(buffer, 0, n);
                if (ms.Length > _ctx.Limits.MaxPartSize)
                {
                    Unread("redaction.unchecked", location, "Compressed content is larger than the part limit and was not verified.");
                    return;
                }
            }

            inflated = ms.ToArray();
        }
        catch (InvalidDataException)
        {
            return;
        }

        if (inflated.Length < 4 || depth > _ctx.Limits.MaxRecursionDepth)
        {
            return;
        }

        // Pixel data is not text: only a literal counts there, as in the picture itself.
        if (image)
        {
            RawLiteral(inflated, location, xml: false);
        }
        else
        {
            Entry(inflated, location, depth + 1, false);
        }
    }

    private void RawLiteral(byte[] bytes, string location, bool xml)
    {
        for (int i = 0; i < _ctx.Plan.Matches.Count; i++)
        {
            RedactionMatch m = _ctx.Plan.Matches[i];
            if (m.IsRegex)
            {
                continue;
            }

            if (BinaryText.Holds(bytes, m.PatternText) && !(xml && OnlyInFormatValues(bytes, m.PatternText)))
            {
                _ctx.Report.Survivor(location + (xml ? " (raw bytes)" : " (raw)"), i);
            }
        }
    }

    // Whether every place the bytes of an XML part hold the literal is a value of the format, such as a position or a type name.
    private bool OnlyInFormatValues(byte[] part, string literal)
    {
        int all = BinaryText.Hits(part, literal).Count();
        return all > 0 && all <= _formatValues.Sum(value => BinaryText.Hits(System.Text.Encoding.UTF8.GetBytes(value), literal).Count());
    }

    private int Survivor(string text, bool literalOnly = false, int minimumMatch = 0)
    {
        var spans = new List<(int Start, int Length)>();
        for (int i = 0; i < _ctx.Plan.Matches.Count; i++)
        {
            spans.Clear();
            if (literalOnly && _ctx.Plan.Matches[i].IsRegex)
            {
                continue;
            }

            _ctx.Plan.Matches[i].FindAll(text, spans, _ctx.Limits, "verify");
            foreach ((int s, int l) in spans)
            {
                if (l < minimumMatch && _ctx.Plan.Matches[i].IsRegex)
                {
                    continue;
                }

                if (!InsideMark(text, s, l))
                {
                    return i;
                }
            }
        }

        return -1;
    }

    // A match is the redaction's own doing only when it lies within a mark that is written there: a pattern such as ".+" matches its marks, and
    // so does a word that is part of an identifier mark. The same letters elsewhere in the text are still a survivor.
    private bool InsideMark(string text, int start, int length)
    {
        foreach (string mark in _ctx.Marks)
        {
            int at = text.IndexOf(mark, StringComparison.Ordinal);
            while (at >= 0)
            {
                if (start >= at && start + length <= at + mark.Length)
                {
                    return true;
                }

                at = text.IndexOf(mark, at + 1, StringComparison.Ordinal);
            }
        }

        return false;
    }

    private void Xml(MarkupDocument doc, string location)
    {
        Walk(doc.DocumentNode, location);
        Foreign(doc, location);

        // Only the outermost package has its labels worked out; the location of one of its parts is its name.
        Func<MarkupNode, string?>? labels = location.Contains('!') ? null : _ctx.LabelsFor("/" + location, doc, doc);
        if (location.Contains('!') && _ctx.Plan.Matches.Count > 0 && HasWordedLevels(doc.Root))
        {
            Unread("redaction.unchecked", location, "The list labels of an embedded document are not worked out.");
        }

        foreach (int match in _readings!.Read(doc.DocumentNode, location, labels))
        {
            _ctx.Report.Survivor(location + " (text)", match);
        }
    }

    // Level text with words or numbers of its own (not only placeholders and punctuation) is part of what each of its paragraphs shows.
    private static bool HasWordedLevels(MarkupNode root) =>
        !root.IsNull && root.LocalNameString == "numbering" && RedactionSupport.Descendants(root).Any(static e => e.LocalNameString == "lvlText"
            && RedactionSupport.Attr(e, "val") is { } text && HasWord(text));

    private static bool HasWord(string levelText)
    {
        for (int i = 0; i < levelText.Length; i++)
        {
            if (levelText[i] == '%')
            {
                i++;
            }
            else if (char.IsLetterOrDigit(levelText[i]))
            {
                return true;
            }
        }

        return false;
    }

    // XML of a vocabulary that nothing here reads as its application would (SVG, ODF, the 2003 formats, custom data): its text is
    // searched joined across elements, both with nothing and with a space between them.
    private void Foreign(MarkupDocument doc, string location)
    {
        MarkupNode root = doc.Root;
        if (root.IsNull)
        {
            return;
        }

        string ns = root.NamespaceUri;
        bool known = ns.StartsWith("http://schemas.openxmlformats.org/", StringComparison.Ordinal) || ns.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal)
            || ns.StartsWith("http://schemas.microsoft.com/office/20", StringComparison.Ordinal) && !ns.StartsWith("http://schemas.microsoft.com/office/word/2003/", StringComparison.Ordinal)
            || ns.Length == 0 && root.LocalNameString == "xml"; // legacy drawings, read as markup text
        if (known)
        {
            return;
        }

        var pieces = new List<string>();
        Gather(doc.DocumentNode, pieces);
        Report(Survivor(string.Concat(pieces)), location, "text");
        Report(Survivor(string.Join(' ', pieces.Select(static p => p.Trim()))), location, "text");

        static void Gather(MarkupNode parent, List<string> into)
        {
            Nesting.Check();
            for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
            {
                if (c.Kind == MarkupNodeKind.Element)
                {
                    Gather(c, into);
                }
                else if (c.Kind is MarkupNodeKind.Text or MarkupNodeKind.CData)
                {
                    string text = c.Kind == MarkupNodeKind.Text ? c.InnerText : Encoding.UTF8.GetString(c.RawContent);
                    if (!(string.IsNullOrWhiteSpace(text) && text.Contains('\n')))
                    {
                        into.Add(text);
                    }
                }
            }
        }
    }

    // Character data cut by comments, processing instructions or CDATA sections, read as one piece.
    private void Joined(MarkupNode parent, string location)
    {
        if (parent.Kind != MarkupNodeKind.Element)
        {
            return;
        }

        var text = new StringBuilder();
        int pieces = 0;
        for (MarkupNode c = parent.FirstChild; ; c = c.NextSibling)
        {
            if (!c.IsNull && c.Kind is MarkupNodeKind.Text or MarkupNodeKind.CData)
            {
                text.Append(c.Kind == MarkupNodeKind.Text ? c.InnerText : Encoding.UTF8.GetString(c.RawContent));
                pieces++;
            }
            else if (c.IsNull || c.Kind == MarkupNodeKind.Element)
            {
                if (pieces > 1)
                {
                    string joined = text.ToString();
                    Report(Survivor(joined), location, "text");
                    Report(Encoded(joined, OoxmlText.IsSmlNode(parent)), location, "text");
                    if (ReadingCheck.IsHeaderOrFooter(parent))
                    {
                        Report(Survivor(ReadingCheck.WithoutCodes(EncodedText.DecodeX(joined))), location, "text");
                    }
                }

                text.Clear();
                pieces = 0;
                if (c.IsNull)
                {
                    return;
                }
            }
        }
    }

    private void Walk(MarkupNode parent, string location)
    {
        Nesting.Check();
        Joined(parent, location);
        for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            switch (c.Kind)
            {
                case MarkupNodeKind.Element:
                    Element(c, location);
                    Walk(c, location);
                    break;
                case MarkupNodeKind.Text:
                case MarkupNodeKind.CData:
                    if (IsRunText(parent))
                    {
                        break; // matched as part of its paragraph, which is checked as a whole
                    }

                    string text = c.Kind == MarkupNodeKind.Text ? c.InnerText : Encoding.UTF8.GetString(c.RawContent);
                    if (Survivor(text) >= 0 && FormatValues.IsText(parent, text))
                    {
                        _formatValues.Add(text);
                        break;
                    }

                    if (FormatValues.IsFormula(parent))
                    {
                        bool[] syntax = FormatValues.FormulaSyntax(text);
                        _formatValues.AddRange(Kept(text, syntax));
                        Report(Survivor(FormatValues.WithoutSyntax(text)), location, "text");
                        break;
                    }

                    Report(Survivor(text), location, "text");
                    Report(Encoded(text, OoxmlText.IsSmlNode(parent)), location, "text");
                    if (ReadingCheck.IsHeaderOrFooter(parent))
                    {
                        Report(Survivor(ReadingCheck.WithoutCodes(EncodedText.DecodeX(text))), location, "text");
                    }

                    break;
                case MarkupNodeKind.Comment:
                case MarkupNodeKind.ProcessingInstruction:
                    Report(Survivor(Encoding.UTF8.GetString(c.RawContent)), location, "comment");
                    break;
            }
        }
    }

    private static IEnumerable<string> Kept(string formula, bool[] syntax)
    {
        for (int i = 0; i < formula.Length;)
        {
            int end = i;
            while (end < formula.Length && syntax[end])
            {
                end++;
            }

            if (end > i)
            {
                yield return formula[i..end];
            }

            i = end + 1;
        }
    }

    // The text of a run belongs to the paragraph-like container it is in: matching is defined over the joined text, so a word split across runs
    // is not a match when one run is looked at alone.
    private static bool IsRunText(MarkupNode leaf)
    {
        if (OoxmlText.Classify(leaf, out _) is not (TextRole.Leaf or TextRole.CodeLeaf))
        {
            return false;
        }

        for (MarkupNode n = leaf.Parent; !n.IsNull; n = n.Parent)
        {
            if (n.Kind == MarkupNodeKind.Element && OoxmlText.Classify(n, out _) == TextRole.Container)
            {
                return true;
            }
        }

        return false;
    }

    private void Element(MarkupNode el, string location)
    {
        Report(Survivor(Encoding.UTF8.GetString(el.RawName), true), location, "name");
        foreach (MarkupAttributeRef a in el.Attributes)
        {
            if (a.IsNamespaceDeclaration)
            {
                // A namespace URI is not content; a literal planted in one is still a leak.
                Report(Survivor(a.Value, true), location, "attribute");
                continue;
            }

            string value = a.Value;
            Report(Survivor(Encoding.UTF8.GetString(a.RawName), true), location, "name");
            if (Survivor(value) >= 0 && FormatValues.IsAttribute(el, a, value))
            {
                _formatValues.Add(value);
                continue;
            }

            Report(Survivor(value), location, "attribute");
            Report(Encoded(value, OoxmlText.IsSmlNode(el)), location, "attribute");
            string level = value;
            for (int i = 0; i < 4 && level.Contains('%', StringComparison.Ordinal); i++)
            {
                try
                {
                    level = Uri.UnescapeDataString(level);
                }
                catch (UriFormatException)
                {
                    break;
                }

                Report(Survivor(level), location, "attribute");
            }
        }
    }

    // The value as a reader decodes it: SpreadsheetML _xHHHH_ escapes, or base64 that holds bytes.
    private int Encoded(string text, bool sml)
    {
        if (sml)
        {
            string decoded = EncodedText.DecodeX(text);
            if (!string.Equals(decoded, text, StringComparison.Ordinal) && Survivor(decoded) is var hit and >= 0)
            {
                return hit;
            }
        }

        if (!EncodedText.TryDecodeBase64(text, out byte[] bytes))
        {
            return -1;
        }

        for (int i = 0; i < _ctx.Plan.Matches.Count; i++)
        {
            RedactionMatch m = _ctx.Plan.Matches[i];
            if (!m.IsRegex && BinaryText.Holds(bytes, m.PatternText))
            {
                return i;
            }
        }

        if (EncodedText.LooksLikeText(bytes))
        {
            foreach (BinaryText.Run run in BinaryText.Runs(bytes))
            {
                int found = Survivor(run.Text);
                if (found >= 0)
                {
                    return found;
                }
            }
        }

        return -1;
    }

    private void Report(int match, string location, string where)
    {
        if (match >= 0)
        {
            _ctx.Report.Survivor($"{location} ({where})", match);
        }
    }
}
