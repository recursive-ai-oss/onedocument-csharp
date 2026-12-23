using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Presentations;

// The numbers PowerPoint writes before auto-numbered paragraphs (ECMA-376 Part 1, buAutoNum): text a reader sees that no run
// holds. They are given without the space after them, so that a number reads on into its paragraph.
internal sealed class BulletLabels : IListLabelSource
{
    private readonly Dictionary<(string Part, long Offset), string> _labels = [];

    public string? LabelFor(string partName, long paragraphOffset) => _labels.GetValueOrDefault((partName, paragraphOffset));

    public static BulletLabels Read(Presentation presentation)
    {
        var labels = new BulletLabels();
        foreach (Slide slide in presentation.Slides)
        {
            labels.Add(slide);
            if (slide.Notes is { } notes)
            {
                labels.Add(notes);
            }
        }

        return labels;
    }

    private void Add(PresentationPart part)
    {
        foreach (Shape shape in part.AllShapes())
        {
            if (shape.TextBody is { } body)
            {
                Add(part.PartName, body);
            }

            if (shape.Table is { } table)
            {
                foreach (TableCell cell in table.Rows.SelectMany(static r => r.Cells))
                {
                    if (cell.TextBody is { } text)
                    {
                        Add(part.PartName, text);
                    }
                }
            }
        }
    }

    private void Add(string part, TextBody body)
    {
        // Per level: the scheme that is counting there and the number it has reached.
        var counting = new (string? Scheme, int Number)[9];
        foreach (TextParagraph paragraph in body.Paragraphs)
        {
            // An empty paragraph shows no number and takes none.
            if (paragraph.Runs.Count == 0)
            {
                continue;
            }

            int level = paragraph.Level;
            BulletFormat bullet = paragraph.ResolveFormat().Bullet;
            Array.Clear(counting, level + 1, counting.Length - level - 1);
            if (bullet.Kind != BulletKind.AutoNumber)
            {
                counting[level] = default;
                continue;
            }

            string scheme = bullet.AutoNumberType ?? "arabicPeriod";
            int number = counting[level].Scheme == scheme ? counting[level].Number + 1 : bullet.StartAt ?? 1;
            counting[level] = (scheme, number);
            if (paragraph.Markup.Node.SourceStart >= 0)
            {
                _labels[(part, paragraph.Markup.Node.SourceStart)] = Text(scheme, number);
            }
        }
    }

    private static string Text(string scheme, int number)
    {
        string digits = scheme.StartsWith("alphaLc", StringComparison.Ordinal) ? Letters(number, 'a')
            : scheme.StartsWith("alphaUc", StringComparison.Ordinal) ? Letters(number, 'A')
            : scheme.StartsWith("romanLc", StringComparison.Ordinal) ? Roman(number).ToLowerInvariant()
            : scheme.StartsWith("romanUc", StringComparison.Ordinal) ? Roman(number)
            : number.ToString(CultureInfo.InvariantCulture);
        return scheme.EndsWith("ParenBoth", StringComparison.Ordinal) ? "(" + digits + ")"
            : scheme.EndsWith("ParenR", StringComparison.Ordinal) ? digits + ")"
            : scheme.EndsWith("Plain", StringComparison.Ordinal) ? digits
            : digits + ".";
    }

    // a to z, then aa to zz, and so on.
    private static string Letters(int number, char first) =>
        number < 1 ? string.Empty : new string((char)(first + ((number - 1) % 26)), Math.Min(((number - 1) / 26) + 1, 32));

    private static string Roman(int number)
    {
        if (number is < 1 or > 3999)
        {
            return number.ToString(CultureInfo.InvariantCulture);
        }

        var sb = new StringBuilder();
        foreach ((int value, string numeral) in (ReadOnlySpan<(int, string)>)[(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")])
        {
            while (number >= value)
            {
                sb.Append(numeral);
                number -= value;
            }
        }

        return sb.ToString();
    }
}
