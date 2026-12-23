using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.NumberFormats;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// A number format can write text of its own around a value, so a value is also searched as it is shown.
internal static class ShownValues
{
    // ECMA-376 Part 1 §18.18.11: a date cell may store its value as ISO 8601 text; this is the number its format shows.
    public static bool IsoSerial(string text, DateSystem system, out double serial)
    {
        bool time = text.Length > 2 && text[2] == ':';
        serial = 0;
        return DateTime.TryParse(time ? "1900-03-01T" + text : text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out DateTime value)
            && (time ? (serial = value.TimeOfDay.TotalDays) >= 0 : ExcelDate.TryToSerial(value, system, out serial));
    }

    public static string Format(string code, double value)
    {
        try
        {
            return NumberFormat.Parse(code).Format(value);
        }
        catch (Exception e) when (e is FormatException or ArgumentException or OfficeException)
        {
            return code; // a code that cannot be read is searched as it is written
        }
    }

    public static bool IsChartCache(MarkupNode element) =>
        element.NamespaceUri.Contains("chart", StringComparison.Ordinal)
        && (element.LocalNameString is "numCache" or "numLit" || (element.LocalNameString == "lvl" && element.Parent.LocalNameString == "numDim"));

    // Every format code a chart part names: its caches, axes and labels.
    public static List<string> ChartCodes(MarkupNode root)
    {
        var codes = new HashSet<string>(StringComparer.Ordinal);
        foreach (MarkupNode e in RedactionSupport.Descendants(root))
        {
            if (e.LocalNameString == "formatCode")
            {
                codes.Add(e.InnerText);
            }
            else if (RedactionSupport.Attr(e, "formatCode") is { } code)
            {
                codes.Add(code);
            }
        }

        return [.. codes.Where(static c => c != "General").Take(64)];
    }

    // The cached points of a chart series that show a match once formatted.
    public static List<(MarkupNode Point, string Shown)> ChartPoints(MarkupNode cache, List<string> codes, Func<string, bool> matches)
    {
        var found = new List<(MarkupNode, string)>();
        foreach (MarkupNode point in RedactionSupport.Descendants(cache).Where(static e => e.LocalNameString == "pt"))
        {
            // A classic chart wraps the value in c:v; chartex writes it in the point.
            string? raw = RedactionSupport.Descendants(point).Where(static e => e.LocalNameString == "v").Select(static e => e.InnerText).FirstOrDefault() ?? point.InnerText;
            if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
            {
                continue;
            }

            foreach (string code in codes)
            {
                string shown = Format(code, value);
                if (matches(shown))
                {
                    found.Add((point, shown));
                    break;
                }
            }
        }

        return found;
    }

    // ECMA-376 Part 1 §18.8.30: the format code of every cell style (cellXfs entry), by index.
    public static List<string> CellFormats(MarkupNode styles)
    {
        var custom = new Dictionary<string, string>(StringComparer.Ordinal);
        var codes = new List<string>();
        foreach (MarkupNode e in RedactionSupport.Descendants(styles))
        {
            if (e.LocalNameString == "numFmt" && e.Parent.LocalNameString == "numFmts")
            {
                custom[RedactionSupport.Attr(e, "numFmtId") ?? string.Empty] = RedactionSupport.Attr(e, "formatCode") ?? "General";
            }
            else if (e.LocalNameString == "xf" && e.Parent.LocalNameString == "cellXfs")
            {
                string id = RedactionSupport.Attr(e, "numFmtId") ?? "0";
                codes.Add(custom.TryGetValue(id, out string? code) ? code
                    : int.TryParse(id, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ? BuiltInFormats.GetCode(n, NumberFormatCulture.Invariant) ?? "General" : "General");
            }
        }

        return codes;
    }

    // ECMA-376 Part 1 §18.8.14: the number formats of differential formats, which conditional formatting puts on a cell when a rule holds.
    public static IEnumerable<string> DifferentialCodes(MarkupNode root) => RedactionSupport.Descendants(root)
        .Where(static e => e.LocalNameString == "numFmt" && e.Parent.LocalNameString == "dxf")
        .Select(static e => RedactionSupport.Attr(e, "formatCode") ?? "General")
        .Where(static c => c != "General");

    // The first of these formats that shows a match for a value, and what it shows. Which rules hold is not worked out: any format may apply.
    public static string? UnderAny(IReadOnlyCollection<string> codes, string raw, bool number, Func<string, bool> matches)
    {
        foreach (string code in codes)
        {
            string shown;
            if (number)
            {
                if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
                {
                    return null;
                }

                shown = Format(code, value);
            }
            else if (code.Contains('@', StringComparison.Ordinal))
            {
                shown = NumberFormat.Parse(code).FormatText(raw);
            }
            else
            {
                continue;
            }

            if (matches(shown))
            {
                return shown;
            }
        }

        return null;
    }

    // The numbers and strings of one worksheet of a workbook that is not opened as one, as their formats show them.
    public static IEnumerable<string> CellTexts(MarkupNode sheet, List<string> formats, List<string> strings, IReadOnlyCollection<string> differential, Func<string, bool> matches)
    {
        foreach (MarkupNode c in RedactionSupport.Descendants(sheet).Where(static e => e.LocalNameString == "c"))
        {
            int style = int.TryParse(RedactionSupport.Attr(c, "s"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int s) ? s : 0;
            bool formatted = style >= 0 && style < formats.Count && formats[style] != "General";
            if (!formatted && differential.Count == 0)
            {
                continue;
            }

            string? type = RedactionSupport.Attr(c, "t");
            var text = new StringBuilder();
            foreach (MarkupNode child in RedactionSupport.Descendants(c).Where(static e => e.LocalNameString is "v" or "t"))
            {
                text.Append(child.InnerText);
            }

            string raw = text.ToString();
            bool dated = false;
            if (type == "d" && IsoSerial(raw, DateSystem.Date1900, out double serial))
            {
                raw = serial.ToString("R", CultureInfo.InvariantCulture);
                dated = true;
            }

            if (type == "s")
            {
                raw = int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int i) && i >= 0 && i < strings.Count ? strings[i] : string.Empty;
            }

            if (UnderAny(differential, raw, dated || type is null or "n", matches) is { } conditional)
            {
                yield return conditional;
            }

            if (!formatted)
            {
                continue;
            }

            if ((dated || type is null or "n") && double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
            {
                yield return Format(formats[style], number);
            }
            else if (type is "s" or "str" or "inlineStr" && formats[style].Contains('@', StringComparison.Ordinal))
            {
                yield return NumberFormat.Parse(formats[style]).FormatText(EncodedText.DecodeX(raw));
            }
        }
    }
}
