using System.Linq;
using System.Globalization;
using System.Text;

namespace RecursiveAI.OneDocument.Redaction.Check;

// The check's own list of number formats whose shown text is known to be what an application shows. It reads the code by itself and does
// not ask the service that formats numbers: what that service gets wrong would otherwise be missed twice. A format that is not on the
// list is not judged to show anything; the question is only whether a cell under it could show what is searched for.
internal sealed class CheckShownFormat
{
    // What a format that is not on the list may write besides digits and the text of its own.
    private enum Script
    {
        None,
        Latin,
        Cyrillic,
        Greek,
        Hebrew,
        Arabic,
        Thai,
        EastAsian,
        EastAsianDate,
        Numerals,
        Unknown,
    }

    private readonly Script _script;
    private readonly bool _anyDigits;
    private readonly string _own;

    private CheckShownFormat(Script script, bool anyDigits, string own) => (_script, _anyDigits, _own) = (script, anyDigits, own);

    // Languages other than English whose full month and day names are written as they are stored in our tables, beside a day or alone.
    private static readonly int[] FullNamesKnown = [0x0407, 0x0807, 0x040C, 0x040A, 0x0C0A, 0x080A, 0x0410, 0x0413, 0x0416, 0x041D, 0x0406, 0x0414];

    // Whether it may show words or signs of its own for a value, so that what it shows cannot be searched for elsewhere.
    public bool WritesWords => _script != Script.None;

    // Null when the format with this number is shown faithfully. code is the one the file defines for the number, if it defines one.
    public static CheckShownFormat? Doubt(int id, string? code)
    {
        if (code is not null)
        {
            return Doubt(code);
        }

        // ECMA-376 Part 1 18.8.30: 0 to 22 and 37 to 49 mean the same everywhere or follow the reader's settings. The others mean what
        // the writer's East Asian or Thai settings say.
        return id is (>= 0 and <= 22) or (>= 37 and <= 49) ? null
            : id is (>= 27 and <= 36) or (>= 50 and <= 58) ? new(Script.EastAsianDate, false, string.Empty)
            : new(Script.Unknown, true, string.Empty);
    }

    public static CheckShownFormat? Doubt(string code)
    {
        var own = new StringBuilder();
        Script names = Script.None;
        int language = 0;
        bool fullNames = false, otherNames = false, numerals = false, calendar = false, unknown = false, weekday = false;
        for (int i = 0; i < code.Length; i++)
        {
            char c = code[i];
            if (c == '"')
            {
                int end = code.IndexOf('"', i + 1);
                end = end < 0 ? code.Length : end;
                own.Append(code, i + 1, end - i - 1);
                i = end;
            }
            else if (c is '\\' or '*' or '_')
            {
                if (++i < code.Length && c != '_')
                {
                    own.Append(code[i]);
                }
            }
            else if (c == '[')
            {
                int end = code.IndexOf(']', i + 1);
                if (end < 0)
                {
                    unknown = true;
                    break;
                }

                Bracket(code.AsSpan(i + 1, end - i - 1), own, ref language, ref numerals, ref calendar, ref unknown);
                i = end;
            }
            else if (char.IsAsciiLetter(c))
            {
                if (code.AsSpan(i).StartsWith("General", StringComparison.OrdinalIgnoreCase))
                {
                    i += 6;
                }
                else if (code.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase))
                {
                    otherNames = true;
                    i += 4;
                }
                else if (code.AsSpan(i).StartsWith("A/P", StringComparison.OrdinalIgnoreCase))
                {
                    otherNames = true;
                    i += 2;
                }
                else
                {
                    char letter = char.ToLowerInvariant(c);
                    int count = 1;
                    while (i + 1 < code.Length && char.ToLowerInvariant(code[i + 1]) == letter)
                    {
                        i++;
                        count++;
                    }

                    if (letter is 'm' or 'd')
                    {
                        fullNames |= count == 4;
                        otherNames |= letter == 'm' ? count is 3 or > 4 : count == 3;
                    }
                    else if (letter == 'g')
                    {
                        otherNames = true;
                    }
                    else if (letter == 'a' && count >= 3)
                    {
                        weekday = true;
                    }
                    else if (letter is not ('y' or 'h' or 's' or 'e' or 'b'))
                    {
                        unknown = true;
                    }
                }
            }
            else if (c is not ('0' or '#' or '?'))
            {
                own.Append(c);
            }
        }

        bool english = language == 0 || (language & 0x3FF) == 0x09;
        if (!english && (otherNames || (fullNames && !FullNamesKnown.Contains(language))))
        {
            names = ScriptOf(language & 0x3FF);
        }

        string text = own.ToString().Normalize(NormalizationForm.FormD);
        return unknown ? new(Script.Unknown, true, text)
            : numerals ? new(Script.Numerals, true, text)
            : weekday ? new(Script.EastAsian, false, text)
            : names != Script.None ? new(names, calendar, text)
            : calendar ? new(Script.None, true, text)
            : null;
    }

    // Colours, conditions and elapsed time are known; a currency and language tag is read; anything else changes how digits are written.
    private static void Bracket(ReadOnlySpan<char> inner, StringBuilder own, ref int language, ref bool numerals, ref bool calendar, ref bool unknown)
    {
        if (inner.Length == 0)
        {
            unknown = true;
        }
        else if (inner[0] == '$')
        {
            ReadOnlySpan<char> tag = inner[1..];
            int dash = tag.IndexOf('-');
            own.Append(dash < 0 ? tag : tag[..dash]);
            if (dash < 0)
            {
                return;
            }

            tag = tag[(dash + 1)..];
            if (uint.TryParse(tag, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint value))
            {
                // F800 and F400 stand for the system's long date and time.
                int id = (int)(value & 0xFFFF);
                language = id is 0xF800 or 0xF400 ? 0 : id;
                calendar |= ((value >> 16) & 0xFF) > 1;
                numerals |= (value >> 24) != 0;
            }
            else if (!tag.StartsWith("x-sys", StringComparison.OrdinalIgnoreCase))
            {
                // A language named by its tag, as in [$-en-US].
                language = tag.StartsWith("en", StringComparison.OrdinalIgnoreCase) ? 0x0409 : -1;
                calendar |= tag.Contains("-x-", StringComparison.OrdinalIgnoreCase) || tag.Contains("-u-", StringComparison.OrdinalIgnoreCase);
            }
        }
        else if (inner[0] is not ('<' or '>' or '=') && !inner.StartsWith("Color", StringComparison.OrdinalIgnoreCase)
            && inner.ToString().ToUpperInvariant() is not ("BLACK" or "BLUE" or "CYAN" or "GREEN" or "MAGENTA" or "RED" or "WHITE" or "YELLOW" or "H" or "HH" or "M" or "MM" or "S" or "SS"))
        {
            numerals = true;
        }
    }

    private static Script ScriptOf(int primary) => primary switch
    {
        0x02 or 0x19 or 0x22 or 0x23 or 0x28 or 0x2F or 0x3F or 0x40 or 0x44 or 0x50 => Script.Cyrillic,
        0x08 => Script.Greek,
        0x0D => Script.Hebrew,
        0x01 or 0x20 or 0x29 => Script.Arabic,
        0x1E => Script.Thai,
        0x04 or 0x11 or 0x12 => Script.EastAsian,
        0x03 or 0x05 or 0x06 or 0x07 or 0x0A or 0x0B or 0x0C or 0x0E or 0x0F or 0x10 or 0x13 or 0x14 or 0x15 or 0x16 or 0x18 or 0x1B or 0x1D or 0x1F
            or 0x21 or 0x24 or 0x25 or 0x26 or 0x27 or 0x2D or 0x36 or 0x38 => Script.Latin,
        _ => Script.Unknown,
    };

    // Whether a cell holding this number could show the term (folded, so in decomposed form).
    public bool CouldShow(string term, double value, bool date1904)
    {
        bool words = false, gap = false, digits = false;
        List<string>? parts = null;
        for (int i = 0; i < term.Length; i++)
        {
            char c = term[i];
            if (char.IsAsciiDigit(c))
            {
                int end = i;
                while (end + 1 < term.Length && char.IsAsciiDigit(term[end + 1]))
                {
                    end++;
                }

                digits = true;
                if (!_anyDigits && !Composed(term[i..(end + 1)], parts ??= Parts(value, date1904), i == 0, end == term.Length - 1))
                {
                    return false;
                }

                i = end;
            }
            else if (char.IsLetter(c) || char.IsNumber(c) || char.IsSurrogate(c))
            {
                if (!_own.Contains(c, StringComparison.OrdinalIgnoreCase) && !Writes(c))
                {
                    return false;
                }

                words |= gap;
                gap = false;
            }
            else if (c == ' ')
            {
                gap = i > 0;
            }
        }

        // Names in a language of Latin letters are single words: several words with no number among them are not a date.
        return digits || !words || _script is not (Script.Latin or Script.Unknown);
    }

    private bool Writes(char c) => _script switch
    {
        Script.Latin => c < '\u0250' || c is >= '\u1E00' and <= '\u1EFF',
        Script.Cyrillic => c is >= '\u0400' and <= '\u052F',
        Script.Greek => c is >= '\u0370' and <= '\u03FF' or >= '\u1F00' and <= '\u1FFF',
        Script.Hebrew => c is >= '\u0590' and <= '\u05FF',
        Script.Arabic => c is >= '\u0600' and <= '\u06FF' or >= '\u0750' and <= '\u077F',
        Script.Thai => c is >= '\u0E00' and <= '\u0E7F',
        Script.EastAsian => c >= '\u1100',
        // Japanese era names are also written as one Latin letter.
        Script.EastAsianDate => c >= '\u1100' || "MTSHRmtshr".Contains(c, StringComparison.Ordinal),
        // Digits of other writing systems and the words that stand for them.
        Script.Numerals => c >= '\u0590',
        Script.Unknown => true,
        _ => false,
    };

    // The numbers a date or time format can take from a value, in the calendars that count from the same days and months.
    private static List<string> Parts(double value, bool date1904)
    {
        var parts = new List<string>();
        double serial = date1904 ? value + 1462 : value < 60 ? value + 1 : value;
        if (!(value >= 0 && serial < 2958466))
        {
            return parts;
        }

        DateTime t = DateTime.FromOADate(serial).AddMilliseconds(0.5);
        int y = t.Year;
        foreach (long n in (long[])[y, y % 100, y + 543, (y + 543) % 100, y - 1911, y - 2018, y - 1988, y - 1925, y - 1911 - 14, y - 1867, t.Month, t.Day, t.Hour,
            ((t.Hour + 11) % 12) + 1, t.Minute, t.Second, (long)(value * 24), (long)(value * 1440), (long)(value * 86400)])
        {
            if (n >= 0)
            {
                string text = n.ToString(CultureInfo.InvariantCulture);
                parts.Add(text);
                if (text.Length == 1)
                {
                    parts.Add("0" + text);
                }
            }
        }

        return parts;
    }

    // Whether a run of digits could be made of these numbers. One at an end of the term may be cut.
    private bool Composed(string run, List<string> parts, bool first, bool last)
    {
        List<string> all = [.. parts, .. _own.Where(char.IsAsciiDigit).Select(static d => d.ToString())];
        var reach = new bool[run.Length + 1];
        reach[0] = true;
        for (int at = 0; at < run.Length; at++)
        {
            if (!reach[at])
            {
                continue;
            }

            foreach (string part in all)
            {
                if (run.AsSpan(at).StartsWith(part, StringComparison.Ordinal))
                {
                    reach[at + part.Length] = true;
                }
                else if (last && part.AsSpan().StartsWith(run.AsSpan(at), StringComparison.Ordinal))
                {
                    reach[run.Length] = true;
                }
            }
        }

        return reach[run.Length] || (first && all.Exists(p => Enumerable.Range(1, Math.Min(run.Length, p.Length))
            .Any(n => run.AsSpan(0, n).SequenceEqual(p.AsSpan(p.Length - n)) && (n == run.Length || Composed(run[n..], parts, false, last)))));
    }
}
