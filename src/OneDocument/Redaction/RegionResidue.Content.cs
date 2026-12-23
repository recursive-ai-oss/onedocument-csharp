using System.Linq;
using System.Security.Cryptography;
using System.Text;
using RecursiveAI.OneDocument.Cfb;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Redaction;

// The text of the files a package holds that are not XML: embedded documents, drawings and objects. A region that takes one out took out
// its text too, and one that cannot be read may have held anything.
internal static partial class RegionResidue
{
    private const int MaximumDepth = 8;

    // Begins a value that stands for content that cannot be read: its hash, so that the same content compares equal, and what it is.
    private const string Unreadable = "\0?";

    private static string Hash(byte[] data) => Convert.ToHexString(SHA256.HashData(data));

    private static void Content(string name, byte[] data, OfficeLimits limits, List<string> values, int depth)
    {
        if (data.Length == 0)
        {
            return;
        }

        void Refuse(string what) => values.Add(Unreadable + Hash(data) + "\0" + what);

        if (depth >= MaximumDepth)
        {
            Refuse("files nested too deeply");
            return;
        }

        switch (CheckBinary.Sniff(data))
        {
            case CheckBinary.Kind.Zip:
                Package held = Read(data, limits, new(StringComparer.Ordinal));
                Gather(held, values, held: true);
                foreach ((string inner, byte[] bytes) in held.Other)
                {
                    Content(inner, bytes, limits, values, depth + 1);
                }

                break;
            case CheckBinary.Kind.Gzip:
                if (CheckBinary.Inflate(data, zlib: false, limits.MaxPartSize) is { } inflated)
                {
                    Content(name, inflated, limits, values, depth + 1);
                }
                else
                {
                    Refuse("compressed data");
                }

                break;
            // Words shown in pictures or spoken in recordings are not read anywhere, and fonts are not text.
            case CheckBinary.Kind.Png or CheckBinary.Kind.Jpeg or CheckBinary.Kind.Gif or CheckBinary.Kind.Bmp or CheckBinary.Kind.Tiff or CheckBinary.Kind.Webp
                or CheckBinary.Kind.Icon or CheckBinary.Kind.Media or CheckBinary.Kind.JpegXr or CheckBinary.Kind.Font:
                break;
            case CheckBinary.Kind.Emf:
                Drawn(data, enhanced: true, values, Refuse);
                break;
            case CheckBinary.Kind.Wmf:
                Drawn(data, enhanced: false, values, Refuse);
                break;
            case CheckBinary.Kind.Compound:
                Object(data, limits, values, depth, Refuse);
                break;
            default:
                string extension = Path.GetExtension(name).ToUpperInvariant();
                if (name.Contains("printerSettings", StringComparison.OrdinalIgnoreCase) || name.Contains("customProperty", StringComparison.OrdinalIgnoreCase)
                    || extension is ".ODTTF" or ".WAV" or ".MP3" or ".MP4" or ".WMA" or ".WMV" or ".AVI" or ".M4A" or ".MOV")
                {
                    break;
                }

                if (extension is ".TXT" or ".CSV" or ".TSV" or ".LOG" or ".VTT" && FinalCheck.PlainTextOf(data) is { } plain)
                {
                    values.AddRange(plain.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
                    break;
                }

                Refuse("a part of a kind that is not known");
                break;
        }
    }

    // The strings a metafile draws: each record, and the records of one line run together, with and without spaces.
    private static void Drawn(byte[] data, bool enhanced, List<string> values, Action<string> refuse)
    {
        var placed = new List<(string Text, double X, double Y)>();
        void Text(string text, double x, double y) => placed.Add((text.TrimEnd('\0'), x, y));
        var eight = new CheckBinary.EightBit();
        string? problem = enhanced ? CheckBinary.Emf(data, Text, static _ => { }, eight) : CheckBinary.Wmf(data, Text, static _ => { }, eight);
        if (problem is not null || eight.Uncertain)
        {
            refuse("a metafile with text");
        }

        values.AddRange(placed.Select(static p => p.Text));
        foreach (IGrouping<double, (string Text, double X, double Y)> line in placed.GroupBy(static p => p.Y).Where(static g => g.Count() > 1))
        {
            List<string> pieces = [.. line.OrderBy(static p => p.X).Select(static p => p.Text)];
            values.Add(string.Concat(pieces));
            values.Add(string.Join(' ', pieces));
        }
    }

    // An embedded object ([MS-OLEDS] 2.3): a package, a packaged file or a cached picture can be read; anything else cannot.
    private static void Object(byte[] data, OfficeLimits limits, List<string> values, int depth, Action<string> refuse)
    {
        const string What = "an embedded object";
        if (!CfbPackage.TryOpen(IO.ByteSource.FromMemory(data), out CfbPackage? file, new OpenContext(limits)) || file is null)
        {
            refuse(What);
            return;
        }

        using (file)
        {
            foreach (Packaging.IPackagePart part in file.Parts)
            {
                string name = part.Name[(part.Name.LastIndexOf('/') + 1)..];
                byte[] content = part.GetBytes().ToArray();
                switch (name)
                {
                    case "\u0001CompObj" or "\u0001Ole" or "\u0003ObjInfo" or "\u0003LinkInfo" or "\u0001Ole10ItemName" or "\u0005SummaryInformation" or "\u0005DocumentSummaryInformation":
                        break;
                    case "Package" or "\u0003EPRINT":
                        Content(name, content, limits, values, depth + 1);
                        break;
                    case "\u0001Ole10Native" when CheckBinary.PackagedFile(content, out string label, out byte[] held):
                        Content(label, held, limits, values, depth + 1);
                        break;
                    case "\u0001Ole10Native" when content.Length > 4 && CheckBinary.Sniff(content.AsSpan(4)) != CheckBinary.Kind.Unknown:
                        Content(name, content[4..], limits, values, depth + 1);
                        break;
                    default:
                        if (name.StartsWith("\u0002OlePres", StringComparison.Ordinal) && CheckBinary.Presented(content, out byte[]? picture))
                        {
                            if (picture is not null)
                            {
                                Content(name, picture, limits, values, depth + 1);
                            }
                        }
                        else
                        {
                            refuse(What);
                        }

                        break;
                }
            }
        }
    }
}
