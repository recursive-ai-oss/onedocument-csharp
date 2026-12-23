using System.Linq;
using System.Buffers.Text;
using System.Text;
using System.Text.RegularExpressions;
using V = RecursiveAI.OneDocument.Redaction.Check.CheckVocabulary;

namespace RecursiveAI.OneDocument.Redaction.Check;

// The last look at a redacted file, made from its bytes alone: nothing here relies on what the redaction did or believes about where
// text can be. Every entry, name, value and nested file is searched; whatever cannot be read, or could put text together in a way not
// known here, keeps the file from being verified.
internal sealed class FinalCheck : ICheckSink
{
    private const int MaximumDepth = 8;
    private const int MaximumFindings = 500;

    private readonly CheckTerms _terms;
    private readonly CheckTerms.Removed _removed;
    private readonly OfficeLimits _limits;
    private readonly RedactionReport _report;
    private readonly CancellationToken _cancellationToken;
    private readonly HashSet<(string, int)> _matches = [];
    private readonly HashSet<string> _copies = new(StringComparer.Ordinal);
    private readonly HashSet<string> _unrecognised = new(StringComparer.Ordinal);
    private long _budget;
    private int _pictures;
    private bool _short;
    private int _depth;
    private string _prefix = string.Empty;

    private FinalCheck(CheckTerms terms, CheckTerms.Removed removed, OfficeLimits limits, RedactionReport report, CancellationToken cancellationToken)
    {
        _terms = terms;
        _removed = removed;
        _limits = limits;
        _report = report;
        _cancellationToken = cancellationToken;
        _budget = limits.MaxTotalUncompressedSize;
    }

    private CheckCalculation? _calculation;

    public static void Run(byte[] output, IReadOnlyList<RedactionMatch> matches, CheckTerms.Removed removed, OfficeLimits limits, RedactionReport report, CancellationToken cancellationToken,
        Func<byte[], CancellationToken, CheckCalculation?>? calculate = null)
    {
        try
        {
            var check = new FinalCheck(new CheckTerms(matches, limits), removed, limits, report, cancellationToken);
            foreach (int index in check._terms.Unsearchable)
            {
                report.Unchecked("redaction.unrecognised", "match " + index.ToString(System.Globalization.CultureInfo.InvariantCulture), "A match made only of invisible characters cannot be searched for.");
            }

            // Said whether or not a copy is found: inside a longer text such a value is not looked for.
            if (removed.HoldsSlight)
            {
                check.Short();
            }

            if (!CheckZip.IsZip(output))
            {
                report.Unchecked("redaction.unrecognised", "/", "The written file is not a package.");
                check.Raw(output, "/", "raw");
                return;
            }

            foreach (string value in removed.Values)
            {
                check._terms.Expect(value);
            }

            check.Calculate(output, calculate);
            check.Package(output);
            if (check._terms.MixturesNotTried)
            {
                report.MixturesNotTried("/");
            }

            if (check._terms.ViewsCapped)
            {
                report.Unchecked("redaction.unrecognised", "/", "Text that can be read in more ways than are tried (list numbers or kinds of formatting in a very long stretch).");
            }

            if (check._terms.Uncomparable)
            {
                report.Unchecked("redaction.unrecognised", "/", "This application runs without globalization data, so an accented character stored in its other form cannot be found.");
            }

            if (check._pictures > 0)
            {
                report.Gap("redaction.pictures-not-read", "/", "Pictures, sound and video were not read: " + check._pictures.ToString(System.Globalization.CultureInfo.InvariantCulture) + ". Words shown in them are not found.");
            }
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            // Whatever goes wrong here, the answer is that the file was not checked.
            report.Unchecked("redaction.unrecognised", "/", "The written file could not be checked (" + e.GetType().Name + ").");
        }
    }

    // What the application would compute and show without it being stored.
    private void Calculate(byte[] output, Func<byte[], CancellationToken, CheckCalculation?>? calculate)
    {
        try
        {
            _calculation = calculate?.Invoke(output, _cancellationToken);
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            Unrecognised("/", "formulas that could not be calculated (" + e.GetType().Name + ")");
        }

        if (_calculation is null)
        {
            return;
        }

        foreach ((string where, string text) in _calculation.Results)
        {
            Search(text, where, "calculated");
        }

        foreach ((string where, string what) in _calculation.Unknown)
        {
            Unrecognised(where, what);
        }
    }

    private string Where(string location)
    {
        bool named = false;
        _terms.Search(location, _ => named = true);
        // A cell's address is not part of anybody's name.
        int cell = location.LastIndexOf('!');
        string name = cell >= 0 && Regex.IsMatch(location.AsSpan(cell + 1), "^[A-Z]{1,3}[0-9]{1,7}$", RegexOptions.None, TimeSpan.FromSeconds(1)) ? location[..cell] : location;
        return named || _removed.FoundIn(name) ? "(a part whose name holds text that was searched for)" : location;
    }

    public void Match(int index, string where, string kind)
    {
        if (_matches.Count < MaximumFindings && _matches.Add((where, index)))
        {
            _report.Survivor(Where(where) + " (" + kind + ")", index);
        }
    }

    public void FormatName(string where)
    {
        if (!_formatName)
        {
            _formatName = true;
            _report.Gap("redaction.format-name", Where(where), "A match is spelled by a name the format itself gives to a kind of content, an element or an attribute. That is not text a reader sees.");
        }
    }

    private bool _formatName;

    public void Short()
    {
        if (!_short)
        {
            _short = true;
            _report.Gap("redaction.region-short-values", "/", "A region removed values of one or two characters. They are too short to tell apart from the same characters elsewhere, so copies of them may remain.");
        }
    }

    public void Copy(string where)
    {
        // Recorded once a place; the first already stops verification, however many are listed.
        if (_copies.Count < MaximumFindings && _copies.Add(where))
        {
            _report.Gap("redaction.region-copy", Where(where), "Text that a region removed also stands here. It was not removed; add it as a match to remove it.");
            _report.Unchecked("redaction.region-text-remains", Where(where), "Text that a region removed is still written.");
        }
    }

    public void Unrecognised(string where, string what)
    {
        if (_unrecognised.Count < MaximumFindings && _unrecognised.Add(where + ": " + what))
        {
            _report.Unchecked("redaction.unrecognised", Where(where) + ": " + what, "Not recognised or not readable, so it may hold text that was not found.");
        }
    }

    // Text in bytes of unknown shape, read in the encodings text is usually kept in.
    private void Raw(ReadOnlySpan<byte> data, string where, string kind)
    {
        if (data.IsEmpty)
        {
            return;
        }

        // Markup inside metadata: comments and elements do not split words for whatever reads it.
        if (data.IndexOf("</"u8) >= 0 || data.IndexOf("<!--"u8) >= 0)
        {
            string markup = Regex.Replace(Encoding.UTF8.GetString(data), @"<!--.*?-->|<\?.*?\?>|<!\[CDATA\[|\]\]>", string.Empty, RegexOptions.Singleline, TimeSpan.FromSeconds(5));
            Search(markup, where, kind);
            Search(System.Net.WebUtility.HtmlDecode(Regex.Replace(markup, "<[^<>]*>", string.Empty, RegexOptions.None, TimeSpan.FromSeconds(5))), where, kind);
        }

        Search(Encoding.UTF8.GetString(data), where, kind);
        if (data.ContainsAnyExceptInRange((byte)1, (byte)0x7F))
        {
            Search(Encoding.Latin1.GetString(data), where, kind);
            Search(Encoding.Unicode.GetString(data), where, kind);
            Search(Encoding.BigEndianUnicode.GetString(data), where, kind);
            if (data.Length > 1)
            {
                Search(Encoding.BigEndianUnicode.GetString(data[1..]), where, kind);
            }

            if (data.Length > 1)
            {
                Search(Encoding.Unicode.GetString(data[1..]), where, kind);
            }
        }
    }

    private void Search(string text, string where, string kind)
    {
        _terms.Search(text, i => Match(i, where, kind));
        if (_removed.FoundIn(text, out bool slight))
        {
            if (slight)
            {
                Short();
            }
            else
            {
                Copy(where);
            }
        }
    }

    private void Package(byte[] file)
    {
        string prefix = _prefix;
        List<CheckZip.Entry> entries = CheckZip.Read(file, _limits, ref _budget,
            (bytes, name) =>
            {
                if (name && V.IsConventionalPath(Encoding.UTF8.GetString(bytes.Span)))
                {
                    return;
                }

                Raw(bytes.Span, prefix.Length == 0 ? "/" : prefix, name ? "name" : "zip data");
                if (name && bytes.Span.Contains((byte)'%'))
                {
                    Search(Uri.UnescapeDataString(Encoding.UTF8.GetString(bytes.Span)), prefix.Length == 0 ? "/" : prefix, "name");
                }
            },
            what => Unrecognised(prefix.Length == 0 ? "/" : prefix, what));

        // Content types say what each entry claims to be.
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var overrides = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var roots = new Dictionary<CheckZip.Entry, CheckNode>();
        var asides = new List<string>();
        foreach (CheckZip.Entry entry in entries)
        {
            _cancellationToken.ThrowIfCancellationRequested();
            if (!entry.Readable || !LooksLikeXml(entry.Data))
            {
                continue;
            }

            try
            {
                asides.Clear();
                CheckNode root = CheckNode.Parse(entry.Data, _limits, asides);
                roots.Add(entry, root);
                foreach (string aside in asides)
                {
                    Search(aside, prefix + "/" + entry.Name, "comment");
                }

                if (entry.Name == "[Content_Types].xml")
                {
                    foreach (CheckNode type in root.Elements)
                    {
                        if (type.Attribute("Extension") is { } extension)
                        {
                            defaults[extension] = type.Attribute("ContentType") ?? string.Empty;
                        }
                        else if (type.Attribute("PartName") is { } part)
                        {
                            overrides[part.TrimStart('/')] = type.Attribute("ContentType") ?? string.Empty;
                        }
                    }
                }
            }
            catch (Exception e) when (e is FormatException or Markup.Xml.XmlSyntaxException or ArgumentException)
            {
                // Judged below, with the other entries that are not XML.
            }
        }

        // Relationships say what each entry is for.
        var roles = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        foreach ((CheckZip.Entry entry, CheckNode root) in roots)
        {
            if (!entry.Name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            int folder = entry.Name.LastIndexOf("_rels/", StringComparison.Ordinal);
            string from = folder > 0 ? entry.Name[..folder] : string.Empty;
            foreach (CheckNode r in root.Elements)
            {
                if (r.Attribute("TargetMode") != "External" && r.Attribute("Target") is { } target && r.Attribute("Type") is { } type)
                {
                    string name = Resolve(from, target);
                    (roles.TryGetValue(name, out HashSet<string>? set) ? set : roles[name] = new(StringComparer.Ordinal)).Add(type[(type.LastIndexOf('/') + 1)..]);
                }
            }
        }

        // Capitals are a matter of this package's own formatting; a file held inside it has its own.
        (bool upper, bool lower, bool first, bool apply) = (_terms.CaseTransforms, _terms.LowerCases, _terms.Capitalizes, _terms.CapitalsApply);
        (_terms.CaseTransforms, _terms.LowerCases, _terms.Capitalizes, _terms.CapitalsApply) = (false, false, false, false);
        var facts = new CheckPackageFacts();
        CheckPackageFacts.Collect([.. roots.Select(static r => (r.Key.Name, r.Value))], facts, _terms);
        foreach (string capped in facts.Capped)
        {
            Unrecognised(prefix.Length == 0 ? "/" : prefix, capped);
        }

        foreach (CheckZip.Entry entry in entries)
        {
            _cancellationToken.ThrowIfCancellationRequested();
            if (!entry.Readable || entry.Name.EndsWith('/') && entry.Data.Length == 0)
            {
                continue;
            }

            string where = prefix + "/" + entry.Name;
            _terms.CapitalsApply = false;
            string type = overrides.GetValueOrDefault(entry.Name)
                ?? (entry.Name.LastIndexOf('.') is >= 0 and int dot ? defaults.GetValueOrDefault(entry.Name[(dot + 1)..]) : null) ?? string.Empty;
            HashSet<string>? role = roles.GetValueOrDefault(entry.Name);
            if (role?.Contains("thumbnail") == true || entry.Name.StartsWith("docProps/thumbnail", StringComparison.OrdinalIgnoreCase))
            {
                if (CheckBinary.Sniff(entry.Data) is not (CheckBinary.Kind.Emf or CheckBinary.Kind.Wmf))
                {
                    Unrecognised(where, "a thumbnail, which shows the page as a picture");
                }
            }

            // A zip that is not a package (a packed file in an embedded object) says nothing about its entries; a text file is read by its name.
            if (_depth > 0 && defaults.Count == 0 && overrides.Count == 0 && Path.GetExtension(entry.Name).ToUpperInvariant() is ".TXT" or ".CSV" or ".TSV" or ".LOG"
                && PlainTextOf(entry.Data) is { } plain)
            {
                Raw(entry.Data, where, "raw");
                Search(plain, where, "text");
                continue;
            }

            // Plain text brought into a document is converted as it stands: every reading of its bytes is searched.
            if (role?.Contains("aFChunk") == true && type.Equals("text/plain", StringComparison.OrdinalIgnoreCase) && IsPlainText(entry.Data))
            {
                // It takes the formatting of the document it is brought into.
                _terms.CapitalsApply = true;
                Raw(entry.Data, where, "imported text");
                continue;
            }

            bool otherContent = role?.Contains("aFChunk") == true && !CheckZip.IsZip(entry.Data);
            if (otherContent)
            {
                Unrecognised(where, "imported content in another format, which the application converts when it opens the file");
            }

            if (roots.TryGetValue(entry, out CheckNode? root))
            {
                bool custom = role?.Contains("customXml") == true || (entry.Name.StartsWith("customXml/item", StringComparison.OrdinalIgnoreCase) && !entry.Name.Contains("Props", StringComparison.OrdinalIgnoreCase));
                // Nothing leads an application to a part that no relationship names; without a namespace it is data, searched whole.
                custom |= role?.Contains("customProperty") == true;
                custom |= role is null && root.Ns.Length == 0 && root.Name is not ("html" or "xml") && type.EndsWith("/xml", StringComparison.Ordinal);
                // A signature shows nothing by itself; every name and value in it is searched like any other.
                custom |= root.Name == "Signature" && root.Ns == "http://www.w3.org/2000/09/xmldsig#" && type.Contains("digital-signature", StringComparison.Ordinal);
                if (!custom && ((root.Ns.Length == 0 && root.Name != "xml") || type.Contains("html", StringComparison.OrdinalIgnoreCase)))
                {
                    Unrecognised(where, "a kind of XML that is not known");
                }

                _terms.CapitalsApply = CanShowCapitals(entry.Name, root, role, facts);
                var walk = new CheckXml(where, facts, _terms, _removed, this, Value)
                {
                    ForeignData = custom,
                    // Workbooks held inside another file are not calculated.
                    Calculated = prefix.Length == 0 ? _calculation?.Covered : null,
                };
                walk.Run(root);
                roots.Remove(entry);
            }
            else
            {
                Binary(entry.Data, where, type, embedded: false);
            }
        }

        (_terms.CaseTransforms, _terms.LowerCases, _terms.Capitalizes, _terms.CapitalsApply) = (upper, lower, first, apply);
    }

    // Whether formatting can show the stored text of this part in capitals. What a workbook's cells hold, properties, data and the
    // package's own lists are read as written; properties and data only until the body is made to show them.
    private static bool CanShowCapitals(string name, CheckNode root, HashSet<string>? role, CheckPackageFacts facts)
    {
        if (root.Family is V.Sml or "x-ext" || name == "[Content_Types].xml" || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || role?.Contains("customProperty") == true)
        {
            return false;
        }

        if (name.StartsWith("docProps/", StringComparison.OrdinalIgnoreCase))
        {
            return facts.BindsData || facts.ShowsProperties;
        }

        bool data = role?.Contains("customXml") == true || name.StartsWith("customXml/", StringComparison.OrdinalIgnoreCase);
        return !data || facts.BindsData;
    }

    // UTF-8, or UTF-16 with its byte-order mark, and nothing an application would take for another format by its first characters.
    private static bool IsPlainText(byte[] data) => PlainTextOf(data) is not null;

    public static string? PlainTextOf(byte[] data)
    {
        bool wide = data is [0xFF, 0xFE, ..] or [0xFE, 0xFF, ..];
        string text;
        try
        {
            text = wide
                ? new UnicodeEncoding(data[0] == 0xFE, false, true).GetString(data.AsSpan(2))
                : new UTF8Encoding(false, true).GetString(data).TrimStart('\uFEFF');
        }
        catch (DecoderFallbackException)
        {
            return null;
        }

        ReadOnlySpan<char> start = text.AsSpan().TrimStart();
        return !text.Contains('\0', StringComparison.Ordinal) && !start.StartsWith("{\\", StringComparison.Ordinal) && !start.StartsWith("<", StringComparison.Ordinal)
            && !start.StartsWith("PK", StringComparison.Ordinal) && !start.StartsWith("MIME-Version", StringComparison.OrdinalIgnoreCase) && !start.StartsWith("Content-Type", StringComparison.OrdinalIgnoreCase)
                ? text
                : null;
    }

    private static string Resolve(string from, string target)
    {
        var parts = new List<string>();
        foreach (string piece in (target.StartsWith('/') ? target : from + target).Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (piece == "..")
            {
                if (parts.Count > 0)
                {
                    parts.RemoveAt(parts.Count - 1);
                }
            }
            else if (piece != ".")
            {
                parts.Add(piece);
            }
        }

        return Uri.UnescapeDataString(string.Join('/', parts));
    }

    private static bool LooksLikeXml(ReadOnlySpan<byte> data)
    {
        if (data.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE]) || data.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF]))
        {
            return true;
        }

        if (data.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]))
        {
            data = data[3..];
        }

        return data.TrimStart(" \t\r\n"u8).StartsWith((byte)'<');
    }

    // Pictures, objects and other content that is not markup is drawn or read as it is stored.
    private void Binary(byte[] data, string where, string type, bool embedded)
    {
        Nesting.Check();
        bool apply = _terms.CapitalsApply;
        _terms.CapitalsApply = false;
        BinaryContent(data, where, type, embedded);
        _terms.CapitalsApply = apply;
    }

    private void BinaryContent(byte[] data, string where, string type, bool embedded)
    {
        if (data.Length == 0)
        {
            return;
        }

        // Cleared space: nothing is written there.
        if (!data.AsSpan().ContainsAnyExcept((byte)0, (byte)0xFF) || IsEmptyXml(data))
        {
            Raw(data, where, "raw");
            return;
        }

        CheckBinary.Kind kind = CheckBinary.Sniff(data);
        string? problem = null;
        void Metadata(ReadOnlyMemory<byte> block) => Raw(block.Span, where, "metadata");
        switch (kind)
        {
            case CheckBinary.Kind.Zip:
                Nested(data, where);
                return;
            case CheckBinary.Kind.Gzip:
                if (_depth < MaximumDepth && CheckBinary.Inflate(data, zlib: false, _budget) is { } inflated)
                {
                    _budget -= inflated.Length;
                    _depth++;

                    // What a value holds in compressed form is judged like what it holds plainly: bytes of no known shape are searched.
                    Binary(inflated, where, type, embedded || (where.EndsWith("!base64", StringComparison.Ordinal) && CheckBinary.Sniff(inflated) == CheckBinary.Kind.Unknown));
                    _depth--;
                    return;
                }

                problem = "compressed data that cannot be read";
                break;
            case CheckBinary.Kind.Png or CheckBinary.Kind.Jpeg or CheckBinary.Kind.Gif or CheckBinary.Kind.Bmp or CheckBinary.Kind.Tiff or CheckBinary.Kind.Webp:
                _pictures++;
                problem = CheckBinary.Picture(kind, data, Math.Min(_budget, _limits.MaxPartSize), Metadata, out int tail);
                if (problem == CheckBinary.AfterPicture)
                {
                    Raw(data, where, "raw");
                    if (Blips(data.AsSpan(tail), where))
                    {
                        problem = null;
                    }
                }
                else if (problem is not null)
                {
                    Raw(data, where, "raw");

                    // Outside the parts that can be compressed, everything in these two has just been read.
                    if (problem == CheckBinary.Damaged && (kind == CheckBinary.Kind.Jpeg
                        || (kind == CheckBinary.Kind.Png && data.AsSpan().IndexOf("zTXt"u8) < 0 && data.AsSpan().IndexOf("iTXt"u8) < 0 && data.AsSpan().IndexOf("iCCP"u8) < 0)))
                    {
                        problem = null;
                    }
                }

                break;
            case CheckBinary.Kind.Icon or CheckBinary.Kind.Media or CheckBinary.Kind.JpegXr:
            case CheckBinary.Kind.Unknown when type.StartsWith("audio/", StringComparison.OrdinalIgnoreCase) || type.StartsWith("video/", StringComparison.OrdinalIgnoreCase):
                _pictures++;
                if (kind == CheckBinary.Kind.Unknown)
                {
                    Raw(data, where, "raw");
                }

                return;
            case CheckBinary.Kind.Emf or CheckBinary.Kind.Wmf:
                {
                    var drawn = new List<Piece>();
                    var placed = new List<(string Text, double X, double Y)>();
                    var spaced = new StringBuilder();
                    void Text(string text, double x, double y)
                    {
                        drawn.Add(new Piece(text.TrimEnd('\0'), true));
                        placed.Add((text.TrimEnd('\0'), x, y));
                        spaced.Append(text.TrimEnd('\0')).Append(' ');
                    }

                    var eight = new CheckBinary.EightBit();
                    problem = kind == CheckBinary.Kind.Emf ? CheckBinary.Emf(data, Text, Metadata, eight) : CheckBinary.Wmf(data, Text, Metadata, eight);

                    // Plain letters and digits read the same in every character set; anything else may be spelled by other bytes.
                    if (eight.Uncertain && !(_terms.PlainAscii && _removed.PlainAscii))
                    {
                        problem ??= "metafile text in a character set that is not known";
                    }

                    _terms.SearchFlow(drawn, i => Match(i, where, "drawn text"));
                    Search(spaced.ToString(), where, "drawn text");
                    foreach (Piece p in drawn)
                    {
                        Search(p.Text, where, "drawn text");
                    }

                    Placed(placed, where);

                    break;
                }

            case CheckBinary.Kind.Font:
                CheckBinary.Font(data, Metadata);
                break;
            case CheckBinary.Kind.Compound:
                Raw(data, where, "raw");
                problem = Compound(data, where);
                break;
            // Caption tracks are plain text with a little markup.
            case CheckBinary.Kind.Unknown when type.Equals("text/vtt", StringComparison.OrdinalIgnoreCase):
                Captions(data, where);
                break;
            default:
                if (type.EndsWith(".obfuscatedFont", StringComparison.OrdinalIgnoreCase) || type.Contains("font", StringComparison.OrdinalIgnoreCase))
                {
                    CheckBinary.Font(data, Metadata);
                    break;
                }

                Raw(data, where, "raw");

                // Printer settings are a device description, and custom properties of a sheet are an add-in's own data; no application
                // shows either as part of the document.
                if (!type.EndsWith(".printerSettings", StringComparison.OrdinalIgnoreCase) && !type.EndsWith(".customProperty", StringComparison.OrdinalIgnoreCase) && !embedded)
                {
                    problem = "content of a kind that is not known";
                }

                break;
        }

        if (problem is not null)
        {
            Unrecognised(where, problem);
        }
    }

    // Text in a drawing is where its records place it, not where they are written. It is read in the order of the places, with and
    // without a space between one record and the next, and, because transforms can move records anywhere, any records that share a
    // line or a column are also tried in every order as the pieces of a match.
    private void Placed(List<(string Text, double X, double Y)> placed, string where)
    {
        if (placed.Count < 2)
        {
            return;
        }

        var sorted = new List<Piece>(placed.Count * 2);
        var joined = new StringBuilder();
        var spaced = new StringBuilder();
        foreach ((string text, _, _) in placed.OrderBy(static p => p.Y).ThenBy(static p => p.X))
        {
            if (sorted.Count > 0)
            {
                sorted.Add(new Piece(" ", false, ["gap"]));
                spaced.Append(' ');
            }

            sorted.Add(new Piece(text, true));
            joined.Append(text);
            spaced.Append(text);
        }

        _terms.SearchFlow(sorted, i => Match(i, where, "drawn text"));
        Search(joined.ToString(), where, "drawn text");
        Search(spaced.ToString(), where, "drawn text");

        foreach (List<string> line in placed.GroupBy(static p => p.Y).Concat(placed.GroupBy(static p => p.X))
            .Where(static g => g.Count() > 1).Select(static g => g.Select(static p => p.Text).ToList()))
        {
            _cancellationToken.ThrowIfCancellationRequested();
            if (!_terms.Spelled(line, _removed, (index) => Match(index, where, "drawn text"), () => Copy(where)))
            {
                Unrecognised(where, "text placed in more pieces than can be put together");
            }
        }
    }

    // Markup that is a declaration and comments, with no element in it.
    private static bool IsEmptyXml(ReadOnlySpan<byte> data)
    {
        if (data.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]))
        {
            data = data[3..];
        }

        while (true)
        {
            data = data.TrimStart(" \t\r\n"u8);
            ReadOnlySpan<byte> close = data.StartsWith("<?"u8) ? "?>"u8 : data.StartsWith("<!--"u8) ? "-->"u8 : default;
            if (close.IsEmpty)
            {
                return data.IsEmpty;
            }

            int end = data.IndexOf(close);
            if (end < 0)
            {
                return false;
            }

            data = data[(end + close.Length)..];
        }
    }

    private bool Blips(ReadOnlySpan<byte> tail, string where)
    {
        if (_depth >= MaximumDepth)
        {
            return false;
        }

        var pictures = new List<byte[]>();
        if (!CheckBinary.Blips(tail, Math.Min(_budget, _limits.MaxPartSize), pictures.Add))
        {
            return false;
        }

        _depth++;
        foreach (byte[] picture in pictures)
        {
            _budget -= picture.Length;
            Binary(picture, where + "!after", string.Empty, embedded: false);
        }

        _depth--;
        return true;
    }

    private void Captions(byte[] data, string where)
    {
        Raw(data, where, "raw");
        string text = System.Net.WebUtility.HtmlDecode(Regex.Replace(Encoding.UTF8.GetString(data), "<[^<>\r\n]*>", string.Empty, RegexOptions.None, TimeSpan.FromSeconds(5)));
        Search(text, where, "captions");

        // What is spoken across cues reads on without the numbers and times between them.
        Search(string.Join(' ', text.Split('\n').Select(static l => l.TrimEnd('\r')).Where(static l => l.Length > 0 && !l.Contains("-->", StringComparison.Ordinal) && !l.All(char.IsAsciiDigit))), where, "captions");
    }

    // An OLE object: streams whose format is known are read; any other stream keeps the file from being verified.
    // [MS-OLEDS] 2.3 names the streams; the whole file has already been searched as bytes, which covers unused space.
    private string? Compound(byte[] data, string where)
    {
        const string Refused = "an embedded or binary file (an OLE object or macros) that cannot be read";
        if (_depth >= MaximumDepth || !RecursiveAI.OneDocument.Cfb.CfbPackage.TryOpen(IO.ByteSource.FromMemory(data), out RecursiveAI.OneDocument.Cfb.CfbPackage? file, new OpenContext(_limits)) || file is null)
        {
            return Refused;
        }

        using (file)
        {
            string? problem = null;
            _depth++;
            foreach (Packaging.IPackagePart part in file.Parts)
            {
                string name = part.Name[(part.Name.LastIndexOf('/') + 1)..];
                byte[] content = part.GetBytes().ToArray();
                string inner = where + "!" + part.Name.TrimStart('/');
                if (part is RecursiveAI.OneDocument.Cfb.CfbStreamPart { IsDamaged: true })
                {
                    problem = Refused;
                }

                Raw(content, inner, "raw");
                switch (name)
                {
                    case "\u0001CompObj" or "\u0001Ole" or "\u0003ObjInfo" or "\u0003LinkInfo" or "\u0005SummaryInformation" or "\u0005DocumentSummaryInformation":
                        break;
                    case "Package" or "\u0003EPRINT":
                        Binary(content, inner, string.Empty, embedded: false);
                        break;
                    // The file as the packager carries it: a zip is read as one, a text file as text.
                    case "\u0001Ole10Native" when CheckBinary.PackagedFile(content, out string label, out byte[] held):
                        if (CheckBinary.Sniff(held) != CheckBinary.Kind.Unknown)
                        {
                            Binary(held, inner, string.Empty, embedded: false);
                        }
                        else if (Path.GetExtension(label).ToUpperInvariant() is ".TXT" or ".CSV" or ".TSV" or ".LOG" && PlainTextOf(held) is { } plain)
                        {
                            Search(plain, inner, "text");
                        }
                        else
                        {
                            problem = Refused;
                        }

                        break;
                    case "\u0001Ole10Native" when content.Length > 4 && CheckBinary.Sniff(content.AsSpan(4)) != CheckBinary.Kind.Unknown:
                        Binary(content[4..], inner, string.Empty, embedded: false);
                        break;
                    default:
                        if (!name.StartsWith("\u0002OlePres", StringComparison.Ordinal) || !Presentation(content, inner))
                        {
                            problem = Refused;
                        }

                        break;
                }
            }

            _depth--;
            return problem;
        }
    }

    private bool Presentation(byte[] data, string where)
    {
        if (!CheckBinary.Presented(data, out byte[]? picture))
        {
            return false;
        }

        if (picture is null)
        {
            _pictures++;
        }
        else
        {
            Binary(picture, where, string.Empty, embedded: false);
        }

        return true;
    }

    private void Nested(byte[] data, string where)
    {
        if (_depth >= MaximumDepth)
        {
            Unrecognised(where, "files nested too deeply to check");
            return;
        }

        string outer = _prefix;
        _prefix = where + "!";
        _depth++;
        try
        {
            Package(data);
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            Unrecognised(where, "a nested package that cannot be read (" + e.GetType().Name + ")");
            Raw(data, where, "raw");
        }
        finally
        {
            _depth--;
            _prefix = outer;
        }
    }

    // A value may hold text in a coded form: percent escapes, the _xHHHH_ escapes of spreadsheets, or a whole file in base64.
    private void Value(string value, string where)
    {
        Nesting.Check();
        if (value.Contains('%', StringComparison.Ordinal))
        {
            Search(Uri.UnescapeDataString(value), where, "escaped value");
        }

        if (value.Contains("_x", StringComparison.Ordinal))
        {
            string decoded = Regex.Replace(value, "_x([0-9A-Fa-f]{4})_", static m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString(), RegexOptions.None, TimeSpan.FromSeconds(1));
            Search(decoded, where, "escaped value");
        }

        if (value.Length < 16)
        {
            return;
        }

        ReadOnlySpan<char> code = value;
        if (value.StartsWith("data:", StringComparison.OrdinalIgnoreCase) && value.IndexOf(',') is >= 0 and int comma)
        {
            code = code[(comma + 1)..];
        }

        if (code.Length < 16 || !Base64.IsValid(code, out int length) || length <= 0)
        {
            return;
        }

        if (length > _budget || _depth >= MaximumDepth)
        {
            Unrecognised(where, "a coded value too large or too deeply nested to check");
            return;
        }

        byte[] bytes = new byte[length];
        if (!Convert.TryFromBase64Chars(code, bytes, out int written))
        {
            return;
        }

        if (written != bytes.Length)
        {
            Array.Resize(ref bytes, written);
        }

        _budget -= written;
        _depth++;

        // Ordinary words and codes are often valid base64 too, and may then decode to something that starts like markup: only real text
        // is taken for it.
        if (LooksLikeXml(bytes) && IsText(bytes))
        {
            CodedMarkup(bytes, where + "!base64");
        }
        else
        {
            // Hashes and salts are base64 too: bytes of no known shape are searched and no more.
            Binary(bytes, where + "!base64", string.Empty, embedded: CheckBinary.Sniff(bytes) == CheckBinary.Kind.Unknown);
        }

        _depth--;
    }

    private static bool IsText(byte[] data)
    {
        try
        {
            string text = data is [0xFF, 0xFE, ..] or [0xFE, 0xFF, ..]
                ? new UnicodeEncoding(data[0] == 0xFE, false, true).GetString(data.AsSpan(2))
                : new UTF8Encoding(false, true).GetString(data);
            return !text.AsSpan().ContainsAnyInRange('\0', '\u0008') && !text.AsSpan().ContainsAnyInRange('\u000E', '\u001F');
        }
        catch (DecoderFallbackException)
        {
            return false;
        }
    }

    // Markup carried inside a value: read as a part of its own, when it can be.
    private void CodedMarkup(byte[] data, string where)
    {
        Raw(data, where, "base64");
        if (IsEmptyXml(data))
        {
            return;
        }

        CheckNode root;
        var asides = new List<string>();
        try
        {
            root = CheckNode.Parse(data, _limits, asides);
        }
        catch (Exception e) when (e is FormatException or Markup.Xml.XmlSyntaxException or ArgumentException)
        {
            Unrecognised(where, "markup held in base64 that cannot be read");
            return;
        }

        foreach (string aside in asides)
        {
            Search(aside, where, "comment");
        }

        // Web pages are converted by what opens them, not read as they stand.
        if (root.Name.Equals("html", StringComparison.OrdinalIgnoreCase))
        {
            Unrecognised(where, "markup held in base64 that cannot be read");
            return;
        }

        new CheckXml(where, new CheckPackageFacts(), _terms, _removed, this, Value) { ForeignData = root.Ns.Length == 0 && root.Name != "xml" }.Run(root);
    }
}
