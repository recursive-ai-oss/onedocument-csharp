using System.Globalization;
using OneFont;
using RecursiveAI.OneDocument.Diagnostics;

namespace RecursiveAI.OneDocument.Layout;

// What a paragraph may cost to lay out. Every character keeps atoms, glyphs and positions until its page is painted.
internal static class TextBudget
{
    // Measured: somewhat under 256 bytes a character for plain text, from the paragraph to the page.
    internal const int BytesPerCharacter = 256;

    // Text is shaped in pieces of at most this many characters, so the shaper's buffers stay small.
    private const int PieceLength = 1 << 14;

    /// <summary>Refuses a paragraph too long to lay out within the allocation limit.</summary>
    internal static void Check(int characters, OfficeLimits limits) =>
        OfficeLimitException.ThrowIfExceeded(
            nameof(OfficeLimits.MaxAllocationBytes),
            Math.Min(limits.MaxAllocationBytes, (long)TextShaping.MaxRunLength * BytesPerCharacter),
            (long)characters * BytesPerCharacter,
            DefectLocation.AtText(0));

    /// <summary>
    /// Where a piece that starts at <paramref name="start"/> and has grown to <paramref name="end"/> is cut, or -1 while it is
    /// short enough: after the last space, else between two characters that do not combine.
    /// </summary>
    internal static int Cut(string text, int start, int end)
    {
        if (end - start < PieceLength)
        {
            return -1;
        }

        int space = text.LastIndexOf(' ', end - 1, end - start - 1);
        if (space > start)
        {
            return space + 1;
        }

        while (end < text.Length && CharUnicodeInfo.GetUnicodeCategory(text, end) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark or UnicodeCategory.Format)
        {
            end += char.IsHighSurrogate(text[end]) && end + 1 < text.Length ? 2 : 1;
        }

        return end;
    }
}
