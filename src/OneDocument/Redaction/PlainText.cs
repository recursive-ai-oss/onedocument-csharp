using System.Text;

namespace RecursiveAI.OneDocument.Redaction;

// A plain-text part (an included text file) as the characters a reader of it sees: UTF-8, or UTF-16 with its byte-order mark. Which code page
// other bytes are in is not recorded, so such a part cannot be read.
internal static class PlainText
{
    public static bool Is(string contentType) => contentType.Equals("text/plain", StringComparison.OrdinalIgnoreCase) || IsCaptions(contentType);

    public static bool IsCaptions(string contentType) => contentType.Equals("text/vtt", StringComparison.OrdinalIgnoreCase);

    public static bool TryDecode(ReadOnlySpan<byte> bytes, out string text, out Encoding encoding)
    {
        encoding = bytes.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE]) ? new UnicodeEncoding(false, true, true)
            : bytes.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF]) ? new UnicodeEncoding(true, true, true)
            : new UTF8Encoding(bytes.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]), true);
        try
        {
            text = encoding.GetString(bytes[encoding.GetPreamble().Length..]);
        }
        catch (DecoderFallbackException)
        {
            text = string.Empty;
            return false;
        }

        // UTF-16 without its mark decodes as UTF-8 with a NUL beside every letter.
        return !text.Contains('\0', StringComparison.Ordinal);
    }
}
