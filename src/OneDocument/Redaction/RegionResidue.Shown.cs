using System.Linq;
using System.Globalization;
using RecursiveAI.OneDocument.NumberFormats;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Redaction;

// What a region held can stand elsewhere in the form it was shown in, or in a form only a field or control gives out: numbers and dates
// under their formats, and the texts a form field or a content control offers.
internal static partial class RegionResidue
{
    // Begins a value that is not text to look for: a number or date shown in words that are not worked out here.
    private const string InWords = "\0!";

    private const string UnshownMessage =
        "The region removed a number or date whose format shows words that are not worked out here, so copies of what it showed cannot be looked for.";

    // The formats conditional formatting puts on parts of a sheet.
    private sealed record SheetFormats(List<(List<(int Top, int Left, int Bottom, int Right)> Ranges, string Code)> Conditional)
    {
        public static SheetFormats Of(CheckNode sheet, CheckPackageFacts facts)
        {
            var found = new List<(List<(int, int, int, int)>, string)>();
            foreach (CheckNode formatting in sheet.Descendants().Where(static e => e.Name == "conditionalFormatting"))
            {
                var ranges = new List<(int, int, int, int)>();
                string where = formatting.Attribute("sqref") ?? formatting.Child("sqref")?.OwnText() ?? string.Empty;
                foreach (string range in where.Split(' ', StringSplitOptions.RemoveEmptyEntries))
                {
                    if (CellRangeRegion.TryParse(range, out int r1, out int c1, out int r2, out int c2))
                    {
                        ranges.Add((r1, c1, r2, c2));
                    }
                }

                foreach (CheckNode rule in formatting.Elements.Where(static e => e.Name == "cfRule"))
                {
                    int dxf = CheckPackageFacts.Number(rule.Attribute("dxfId"), -1);
                    string? code = dxf >= 0 && dxf < facts.DifferentialFormats.Count ? facts.DifferentialFormats[dxf]
                        : rule.Child("dxf")?.Child("numFmt")?.Attribute("formatCode");
                    if (code is not null)
                    {
                        found.Add((ranges, code));
                    }
                }
            }

            return new SheetFormats(found);
        }

        // A cell that does not say where it is may be under any of them.
        public IEnumerable<string> At(string? reference)
        {
            bool placed = CellRangeRegion.TryParseCell(reference ?? string.Empty, out int row, out int column);
            return Conditional.Where(f => !placed || f.Ranges.Count == 0 || f.Ranges.Exists(r => row >= r.Top && row <= r.Bottom && column >= r.Left && column <= r.Right))
                .Select(static f => f.Code);
        }
    }

    private sealed record ChartFormats(List<string> Codes, bool Date1904)
    {
        public static ChartFormats Of(CheckNode chart) => new(
            [.. chart.Descendants().Where(static e => e.Name == "numFmt").Select(static e => e.Attribute("formatCode")).OfType<string>().Distinct(StringComparer.Ordinal)],
            chart.Descendants().Any(static e => e.Name == "date1904" && e.Attribute("val") is not ("0" or "false")));
    }

    // The forms a cell shows its stored value in, under its style and whatever conditional formatting applies.
    private static void CellShown(CheckNode cell, CheckPackageFacts facts, SheetFormats sheet, List<string> values)
    {
        string? type = cell.Attribute("t");
        string? stored = cell.Child("v")?.OwnText();
        string? text = null;
        double? number = null;
        var codes = new List<string>(sheet.At(cell.Attribute("r")));
        if (cell.Child("is") is { } inline)
        {
            text = CheckPackageFacts.RichText(inline);
        }
        else if (type == "s")
        {
            text = int.TryParse(stored, out int index) && index >= 0 && index < facts.SharedStrings.Count ? facts.SharedStrings[index] : null;
        }
        else if (type == "str")
        {
            text = stored;
        }
        else if (type is null or "n")
        {
            number = double.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out double n) && double.IsFinite(n) ? n : null;
        }
        else if (type == "d" && stored is not null)
        {
            // ECMA-376 Part 1 18.18.11: a date may be stored as its ISO 8601 text; it is shown through the cell's format like any other.
            number = CheckXml.IsoSerial(stored, facts.DateSystem == DateSystem.Date1904, out double serial) ? serial : null;
        }

        if (text is null && number is null)
        {
            return;
        }

        int style = CheckPackageFacts.Number(cell.Attribute("s"), 0);
        var formats = new List<NumberFormat?> { style >= 0 && style < facts.CellFormats.Count ? facts.CellFormats[style] : null };
        bool words = number is not null && style >= 0 && style < facts.CellDoubts.Count && facts.CellDoubts[style]?.WritesWords == true;
        foreach (string code in codes)
        {
            formats.Add(NumberFormat.TryParse(code, out NumberFormat? format, out _) ? format : null);
            words |= number is not null && CheckShownFormat.Doubt(code)?.WritesWords == true;
        }

        // A date stored as one is shown as a date even where the style says nothing about it.
        if (type == "d")
        {
            formats.Add(NumberFormat.GetBuiltIn(14));
        }

        foreach (NumberFormat format in formats.OfType<NumberFormat>())
        {
            string shown = number is { } n ? format.Format(n, new FormatOptions(facts.DateSystem)) : format.FormatText(text!);
            if (shown != (text ?? stored))
            {
                values.Add(shown);
            }
        }

        if (words)
        {
            values.Add(InWords + stored);
        }
    }

    // A chart's cached numbers, as its own formats and those of its labels and axes show them.
    private static void ChartNumbers(CheckNode cache, ChartFormats chart, List<string> values)
    {
        if (cache.Name is not ("numCache" or "numLit" or "lvl"))
        {
            return;
        }

        string? own = cache.Child("formatCode")?.OwnText() ?? cache.Attribute("formatCode");
        foreach (CheckNode point in cache.Elements.Where(static e => e.Name == "pt"))
        {
            string stored = point.Child("v")?.OwnText() ?? point.OwnText();
            if (!double.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) || !double.IsFinite(number))
            {
                continue;
            }

            foreach (string code in new[] { own, point.Attribute("formatCode") }.OfType<string>().Concat(chart.Codes))
            {
                if (!NumberFormat.TryParse(code, out NumberFormat? format, out _))
                {
                    continue;
                }

                string shown = format.Format(number, new FormatOptions(chart.Date1904 ? DateSystem.Date1904 : DateSystem.Date1900));
                if (shown != stored)
                {
                    values.Add(shown);
                }

                if (CheckShownFormat.Doubt(code)?.WritesWords == true)
                {
                    values.Add(InWords + stored);
                }
            }
        }
    }

    // What a field or control is given and may show later: ECMA-376 Part 1 17.16 (form field data) and 17.5.2 (content control lists).
    private static void Given(CheckNode e, List<string> values)
    {
        void Add(string? value)
        {
            if (value is not null)
            {
                values.Add(value);
            }
        }

        if (e.Name == "item" && e.Attribute("val") is { } item)
        {
            values.Add(item);
        }

        if (e.Family != CheckVocabulary.Wml)
        {
            return;
        }

        switch (e.Name)
        {
            case "helpText" or "statusText" or "listEntry":
                Add(e.Attribute("val"));
                break;
            case "textInput":
                Add(e.Child("default")?.Attribute("val"));
                break;
            case "listItem":
                Add(e.Attribute("displayText"));
                Add(e.Attribute("value"));
                break;
            case "date" when e.Attribute("fullDate") is { } full:
                BoundDate(e, full, values);
                break;
        }
    }

    // A date control keeps the date it shows beside the text, and writes it out again in its own format.
    private static void BoundDate(CheckNode control, string full, List<string> values)
    {
        values.Add(full);
        string format = control.Child("dateFormat")?.Attribute("val") ?? "M/d/yyyy";
        string language = control.Child("lid")?.Attribute("val") ?? "en-US";
        if (full.Length < 10 || !DateTime.TryParseExact(full.AsSpan(0, 10), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date))
        {
            return;
        }

        if (!language.StartsWith("en", StringComparison.OrdinalIgnoreCase) && (format.Contains("MMM", StringComparison.Ordinal) || format.Contains("ddd", StringComparison.Ordinal)))
        {
            values.Add(InWords + full);
            return;
        }

        try
        {
            values.Add(date.ToString(format.Length == 1 ? "%" + format : format, CultureInfo.InvariantCulture));
        }
        catch (FormatException)
        {
            values.Add(InWords + full);
        }
    }
}
