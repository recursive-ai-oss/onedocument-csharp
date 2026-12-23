using System.Buffers.Binary;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace RecursiveAI.OneDocument.Redaction;

// Binary content that can be read as its application reads it: an embedded object in a compound file, stream by stream ([MS-OLEDS]),
// and the text of a caption file.
internal sealed partial class RedactionVerifier
{
    // True when every stream of the object is of a kind that was searched as it reads; false leaves the object unchecked.
    private bool OleObject(byte[] file, string location, int depth)
    {
        if (depth >= _ctx.Limits.MaxRecursionDepth || !CompoundFileMap.TryRead(file, out List<CompoundFileMap.StreamMap> streams) || streams.Count == 0)
        {
            return false;
        }

        bool read = true;
        foreach (CompoundFileMap.StreamMap stream in streams)
        {
            byte[] data = stream.Read(file);
            string name = stream.Path[(stream.Path.LastIndexOf('/') + 1)..];
            string at = location + "[" + stream.Path + "]";
            bool package = name == "Package" && Entry(data, at, depth + 1, false) && BinaryText.IsZip(data);
            if (package)
            {
                continue;
            }

            RawLiteral(data, at, xml: false);
            foreach (BinaryText.Run run in BinaryText.Runs(data))
            {
                Report(Survivor(run.Text, minimumMatch: 4), at, "raw");
            }

            read &= name switch
            {
                // Descriptions and links: their strings are stored as they read.
                "\u0001Ole" or "\u0001CompObj" or "\u0003ObjInfo" or "\u0001Ole10ItemName" or "\u0005SummaryInformation" or "\u0005DocumentSummaryInformation" => true,
                "\u0001Ole10Native" => NativePackage(data, at, depth),
                "\u0003EPRINT" => Preview(data, 0, at),
                _ => name.StartsWith("\u0002OlePres", StringComparison.Ordinal) && Presentation(data, at),
            };
        }

        return read;
    }

    private bool Preview(byte[] data, int start, string location)
    {
        var drawn = new List<string>();
        if (Pictures.Inspect(data[start..], _ctx.Limits.MaxPartSize, drawn) != Pictures.Content.None)
        {
            return false;
        }

        Drawn(drawn, location);
        return true;
    }

    // [MS-OLEDS] OLEPresentationStream: a clipboard format, a target device, five values, the size and the picture.
    private bool Presentation(byte[] data, string location)
    {
        if (data.Length < 44 || BinaryPrimitives.ReadInt32LittleEndian(data) != -1 || BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(4)) is not (3 or 14))
        {
            return false;
        }

        long target = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(8));
        long size = 8 + Math.Max(target, 4) + 28;
        return size < data.Length && Preview(data, (int)size, location);
    }

    // The stream a packaged file is carried in, as files show it (the specification leaves it to the object's program): a size, a flag word,
    // a label and a path, a type word, a temporary path with its length, then the file's length and bytes.
    private bool NativePackage(byte[] data, string location, int depth)
    {
        int at = 6;
        if (data.Length < 16 || BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(4)) != 2 || !Word(out string label) || !Word(out string path))
        {
            return false;
        }

        at += 4;
        if (at + 4 > data.Length)
        {
            return false;
        }

        long skip = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at));
        at += 4;
        if (skip > data.Length - at - 4)
        {
            return false;
        }

        at += (int)skip;
        long length = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at));
        at += 4;
        if (length > data.Length - at)
        {
            return false;
        }

        Report(Survivor(label), location, "name");
        Report(Survivor(path), location, "name");
        byte[] content = data.AsSpan(at, (int)length).ToArray();
        if (BinaryText.IsZip(content))
        {
            return Entry(content, location, depth + 1, false);
        }

        string extension = Path.GetExtension(label).ToUpperInvariant();
        if (extension is not (".TXT" or ".LOG" or ".CSV" or ".TSV") || !PlainText.TryDecode(content, out string plain, out _))
        {
            return false;
        }

        Report(Survivor(plain), location, "text");
        return true;

        bool Word(out string value)
        {
            int end = Array.IndexOf(data, (byte)0, at);
            value = end < 0 ? string.Empty : Encoding.Latin1.GetString(data, at, end - at);
            at = end + 1;
            return end >= 0;
        }
    }

    // A word may be drawn in pieces, so the strings of a picture are also read on from one another.
    private void Drawn(List<string> drawn, string location)
    {
        foreach (string text in drawn.Count > 1 ? drawn.Append(string.Concat(drawn)).Append(string.Join(' ', drawn)) : drawn)
        {
            Report(Survivor(text), location, "picture text");
        }
    }

    // WebVTT: tags within a cue and character references are not shown as written, and a cue wraps over lines.
    private void Captions(string text, string location)
    {
        string shown = CueTag().Replace(text, string.Empty)
            .Replace("&lt;", "<", StringComparison.Ordinal).Replace("&gt;", ">", StringComparison.Ordinal).Replace("&nbsp;", "\u00A0", StringComparison.Ordinal)
            .Replace("&lrm;", string.Empty, StringComparison.Ordinal).Replace("&rlm;", string.Empty, StringComparison.Ordinal).Replace("&amp;", "&", StringComparison.Ordinal);
        Report(Survivor(shown), location, "text");
        Report(Survivor(shown.ReplaceLineEndings(" ")), location, "text");
    }

    [GeneratedRegex("<[^<>]*>", RegexOptions.CultureInvariant)]
    private static partial Regex CueTag();

    // Content shorter than every literal cannot hold one.
    private bool TooShort(byte[] content) =>
        _ctx.Plan.Matches.All(m => !m.IsRegex && content.Length < m.CanonicalText.Length);
}
