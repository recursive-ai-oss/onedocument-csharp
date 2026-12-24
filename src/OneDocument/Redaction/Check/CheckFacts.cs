using System.Linq;
using System.Globalization;
using System.Text;
using RecursiveAI.OneDocument.NumberFormats;
using V = RecursiveAI.OneDocument.Redaction.Check.CheckVocabulary;

namespace RecursiveAI.OneDocument.Redaction.Check;

// Where the walk puts what it finds.
internal interface ICheckSink
{
    void Match(int index, string where, string kind);

    void Copy(string where);

    void Short();

    void Unrecognised(string where, string what);

    // A match is spelled by a name the format gives to a kind of content, an element or an attribute.
    void FormatName(string where);
}

// What one package says about its own text before any part is judged: styles that may hide, list labels, shared strings and cell formats.
internal sealed class CheckPackageFacts
{
    private const int MaximumLabelValue = 10_000;

    /// <summary>Gets what was too much to work out here, so that the file is not taken as checked.</summary>
    public HashSet<string> Capped { get; } = new(StringComparer.Ordinal);

    public HashSet<string> UncertainStyles { get; } = new(StringComparer.Ordinal);

    /// <summary>Gets the styles that may hide by colour or size, which depend on what is behind the text.</summary>
    public HashSet<string> FaintStyles { get; } = new(StringComparer.Ordinal);

    public HashSet<string> NumberedStyles { get; } = new(StringComparer.Ordinal);

    public bool DefaultParagraphUncertain { get; private set; }

    public bool DefaultRunUncertain { get; private set; }

    public bool DrawingDefaultsUncertain { get; private set; }

    /// <summary>Gets the list instances that paragraphs or styles name.</summary>
    public HashSet<string> UsedNumbers { get; } = new(StringComparer.Ordinal);

    /// <summary>Gets the list levels that paragraphs or styles name, and the first.</summary>
    public HashSet<int> UsedLevels { get; } = [0];

    public HashSet<string> WordLabels { get; } = new(StringComparer.Ordinal);

    public HashSet<string> DrawingLabels { get; } = new(StringComparer.Ordinal);

    public List<string> SharedStrings { get; } = [];

    public List<NumberFormat?> CellFormats { get; } = [];

    /// <summary>Gets, beside each cell format, what says that its shown text is not known here, or null.</summary>
    public List<CheckShownFormat?> CellDoubts { get; } = [];

    public List<string?> DifferentialFormats { get; } = [];

    public DateSystem DateSystem { get; private set; }

    public List<string> SheetNames { get; } = [];

    public List<NumberFormat> PivotFormats { get; } = [];

    public List<CheckShownFormat> PivotDoubts { get; } = [];

    /// <summary>Gets a value saying that content controls show data kept outside the body, in custom XML or the properties.</summary>
    public bool BindsData { get; private set; }

    /// <summary>Gets a value saying that a field may show a document property.</summary>
    public bool ShowsProperties { get; private set; }

    private static readonly string[] PropertyFields = ["DOCPROPERTY", "TITLE", "SUBJECT", "AUTHOR", "KEYWORDS", "COMMENTS", "INFO", "LASTSAVEDBY"];

    /// <summary>Gets how date controls filled from data kept elsewhere show it: the format and its language.</summary>
    public List<(string Format, string Language)> BoundDates { get; } = [];

    private int _numberedParagraphs;
    private readonly Dictionary<int, string> _codes = [];

    public static void Collect(IReadOnlyList<(string Name, CheckNode Root)> parts, CheckPackageFacts facts, CheckTerms terms)
    {
        var basedOn = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        var numbering = new List<CheckNode>();
        // Field instructions run together: one may be cut into several runs.
        var instructions = new StringBuilder();
        foreach ((string _, CheckNode root) in parts)
        {
            string? family = root.Family;
            if (family == V.Svg && root.Descendants().Any(static e => CapitalsStyle(e.Attribute("text-transform")) || CapitalsStyle(e.Attribute("font-variant"))
                || CapitalsStyle(e.Attribute("style")) || (e.Name == "style" && CapitalsStyle(e.OwnText()))))
            {
                terms.CaseTransforms = true;
                foreach (CheckNode e in root.Descendants())
                {
                    string css = e.Attribute("text-transform") + " " + e.Attribute("style") + " " + (e.Name == "style" ? e.OwnText() : null);
                    terms.LowerCases |= css.Contains("lowercase", StringComparison.Ordinal);
                    terms.Capitalizes |= css.Contains("capitalize", StringComparison.Ordinal);
                }
            }

            foreach (CheckNode e in root.Descendants())
            {
                string? f = e.Family;
                facts.BindsData |= e.Name == "dataBinding";
                if (e.Name == "sdtPr" && e.Child("dataBinding") is not null && e.Child("date") is { } date)
                {
                    var shown = (date.Child("dateFormat")?.Attribute("val") ?? "M/d/yyyy", date.Child("lid")?.Attribute("val") ?? "en-US");
                    if (!facts.BoundDates.Contains(shown))
                    {
                        if (facts.BoundDates.Count < 256)
                        {
                            facts.BoundDates.Add(shown);
                        }
                        else
                        {
                            facts.Capped.Add("more date formats of bound controls than are tried");
                        }
                    }
                }

                if (f == V.Wml)
                {
                    if (e.Name == "instrText")
                    {
                        instructions.Append(e.OwnText());
                    }
                    else if (e.Name == "fldSimple")
                    {
                        instructions.Append(' ').Append(e.Attribute("instr")).Append(' ');
                    }
                    else if (e.Name == "fldChar" && e.Attribute("fldCharType") == "begin")
                    {
                        instructions.Append(' ');
                    }

                    if (e.Name is "caps" or "smallCaps")
                    {
                        terms.CaseTransforms = true;
                    }
                    else if (e.Name == "numPr")
                    {
                        if (e.Child("numId")?.Attribute("val") is { } number)
                        {
                            facts.UsedNumbers.Add(number);
                        }

                        facts.UsedLevels.Add(Number(e.Child("ilvl")?.Attribute("val"), 0));
                        facts._numberedParagraphs++;
                    }
                }
                else if (f == V.Dml)
                {
                    // ECMA-376 Part 1 20.1.10.64: "all" and "small" show capitals. The cap of a line end is something else.
                    if (e.Attribute("cap") is "all" or "small")
                    {
                        terms.CaseTransforms = true;
                    }

                    if (e.Name == "defRPr" && DrawingRunHides(e))
                    {
                        facts.DrawingDefaultsUncertain = true;
                    }
                    else if (e.Name == "buChar" && e.Attribute("char") is { Length: > 0 } bullet)
                    {
                        facts.DrawingLabels.Add(bullet);
                    }
                    else if (e.Name == "buAutoNum" && e.Attribute("type") is { } type)
                    {
                        AddAutoNumbers(facts.DrawingLabels, type, Number(e.Attribute("startAt"), 1));
                    }
                }
            }

            if (family == V.Wml && root.Name == "styles")
            {
                CollectStyles(root, facts, basedOn);
            }
            else if (family == V.Wml && root.Name == "numbering")
            {
                numbering.Add(root);
            }
            else if (family == V.Sml && root.Name == "sst")
            {
                foreach (CheckNode si in root.Elements)
                {
                    facts.SharedStrings.Add(Unescape(RichText(si)));
                }
            }
            else if (family == V.Sml && root.Name == "styleSheet")
            {
                CollectCellFormats(root, facts);
            }
            else if (family == V.Sml && root.Name == "workbook")
            {
                if (root.Child("workbookPr")?.Attribute("date1904") is "1" or "true")
                {
                    facts.DateSystem = DateSystem.Date1904;
                }

                facts.SheetNames.AddRange(root.Descendants().Where(static e => e.Name == "sheet").Select(static e => e.Attribute("name") ?? string.Empty));
            }
        }

        string fields = instructions.ToString();
        facts.ShowsProperties = Array.Exists(PropertyFields, name => fields.Contains(name, StringComparison.OrdinalIgnoreCase));

        // A style built on, or linked with, one that may hide can hide too.
        for (bool grew = true; grew;)
        {
            grew = false;
            foreach ((string style, List<string> parents) in basedOn)
            {
                foreach (string parent in parents)
                {
                    grew |= facts.UncertainStyles.Contains(parent) && facts.UncertainStyles.Add(style);
                    grew |= facts.FaintStyles.Contains(parent) && facts.FaintStyles.Add(style);
                    grew |= facts.NumberedStyles.Contains(parent) && facts.NumberedStyles.Add(style);
                }
            }
        }

        var pivotIds = new HashSet<int>(parts.SelectMany(static p => p.Root.Descendants())
            .Where(static e => e.Name is "cacheField" or "dataField" or "pivotField").Select(static e => Number(e.Attribute("numFmtId"), 0)).Where(static id => id != 0));
        if (pivotIds.Count > 256)
        {
            facts.Capped.Add("more number formats in pivot tables than are tried");
        }

        foreach (int id in pivotIds.Take(256))
        {
            string? code = facts._codes.GetValueOrDefault(id) ?? NumberFormat.GetBuiltInCode(id);
            if (code is not null && NumberFormat.TryParse(code, out NumberFormat? format, out _))
            {
                facts.PivotFormats.Add(format);
            }

            if (CheckShownFormat.Doubt(id, facts._codes.GetValueOrDefault(id)) is { } doubt)
            {
                facts.PivotDoubts.Add(doubt);
            }
        }

        foreach (CheckNode root in numbering)
        {
            CollectLabels(root, facts, terms);
        }
    }

    private static bool CapitalsStyle(string? css) => css is not null
        && (css.Contains("uppercase", StringComparison.Ordinal) || css.Contains("lowercase", StringComparison.Ordinal) || css.Contains("capitalize", StringComparison.Ordinal) || css.Contains("small-caps", StringComparison.Ordinal));

    private static void CollectStyles(CheckNode root, CheckPackageFacts facts, Dictionary<string, List<string>> basedOn)
    {
        foreach (CheckNode e in root.Elements)
        {
            if (e.Name == "docDefaults")
            {
                bool hides = e.Descendants().Any(static d => d.Name == "rPr" && WordRunHides(d, null));
                facts.DefaultParagraphUncertain |= hides;
                facts.DefaultRunUncertain |= hides;
            }
            else if (e.Name == "style" && e.Attribute("styleId") is { } id)
            {
                bool hides = e.Descendants().Any(static d => d.Name == "rPr" && WordRunHides(d, null));
                if (hides)
                {
                    facts.UncertainStyles.Add(id);
                    if (e.Attribute("default") is "1" or "true" or "on")
                    {
                        facts.DefaultParagraphUncertain |= e.Attribute("type") == "paragraph";
                        facts.DefaultRunUncertain |= e.Attribute("type") is "paragraph" or "character";
                    }
                }

                if (e.Descendants().Any(static d => d.Name == "rPr" && WordRunFaint(d, null)))
                {
                    facts.FaintStyles.Add(id);
                }

                if (e.Descendants().Any(static d => d.Name == "numPr"))
                {
                    facts.NumberedStyles.Add(id);
                }

                foreach (CheckNode parent in e.Elements.Where(static c => c.Name is "basedOn" or "link"))
                {
                    if (parent.Attribute("val") is { } p)
                    {
                        (basedOn.TryGetValue(id, out List<string>? list) ? list : basedOn[id] = []).Add(p);
                    }
                }
            }
        }
    }

    // Whether run formatting may keep a reader from seeing the text, or belongs to one way of reading it.
    public static bool WordRunHides(CheckNode runProperties, HashSet<string>? uncertainStyles)
    {
        foreach (CheckNode p in runProperties.Elements)
        {
            if (SwitchesHidingOff(p))
            {
                continue;
            }

            if (!V.WordCertainProperties.Contains(p.Name))
            {
                return true;
            }

            string? val = p.Attribute("val");
            if ((p.Name == "color" && (string.Equals(val, "FFFFFF", StringComparison.OrdinalIgnoreCase) || p.Attribute("themeColor") is "background1" or "light1"))
                || (p.Name == "sz" && Number(val, 20) <= 4)
                || (p.Name == "w" && Number(val, 100) < 10)
                || (p.Name == "rStyle" && val is not null && uncertainStyles?.Contains(val) == true))
            {
                return true;
            }
        }

        return false;
    }

    // Whether something other than the hidden-text switches may keep a reader from seeing the text.
    public static bool WordRunFaint(CheckNode runProperties, HashSet<string>? faintStyles)
    {
        foreach (CheckNode p in runProperties.Elements)
        {
            if (p.Name is "vanish" or "specVanish" or "webHidden")
            {
                continue;
            }

            string? val = p.Attribute("val");
            if (!V.WordCertainProperties.Contains(p.Name)
                || (p.Name == "color" && (string.Equals(val, "FFFFFF", StringComparison.OrdinalIgnoreCase) || p.Attribute("themeColor") is "background1" or "light1"))
                || (p.Name == "sz" && Number(val, 20) <= 4)
                || (p.Name == "w" && Number(val, 100) < 10)
                || (p.Name == "rStyle" && val is not null && faintStyles?.Contains(val) == true))
            {
                return true;
            }
        }

        return false;
    }

    public static bool SwitchesHidingOff(CheckNode property) =>
        property.Name is "vanish" or "specVanish" or "webHidden" && property.Attribute("val") is "0" or "false" or "off";

    public static bool DrawingRunHides(CheckNode runProperties)
    {
        if (Number(runProperties.Attribute("sz"), 1800) <= 400)
        {
            return true;
        }

        foreach (CheckNode c in runProperties.Elements)
        {
            if (c.Name is "noFill" or "pattFill" or "grpFill" or "blipFill" or "gradFill" or "effectLst" or "effectDag")
            {
                return c.Name is not "effectLst" || c.Elements.Any();
            }

            if (c.Name == "solidFill" && c.Descendants().Any(static d =>
                (d.Name == "srgbClr" && string.Equals(d.Attribute("val"), "FFFFFF", StringComparison.OrdinalIgnoreCase))
                || (d.Name == "schemeClr" && d.Attribute("val") is "bg1" or "lt1")
                || d.Name is "alpha" or "alphaMod"))
            {
                return true;
            }
        }

        return false;
    }

    private static void CollectLabels(CheckNode root, CheckPackageFacts facts, CheckTerms terms)
    {
        int last = Math.Min(facts._numberedParagraphs + 1, MaximumLabelValue);
        if (facts._numberedParagraphs >= MaximumLabelValue)
        {
            facts.Capped.Add("list numbers higher than are worked out");
        }
        foreach (CheckNode level in root.Descendants())
        {
            if (level.Name != "lvl")
            {
                continue;
            }

            string format = level.Child("numFmt")?.Attribute("val") ?? "decimal";
            string text = level.Child("lvlText")?.Attribute("val") ?? string.Empty;
            int start = Number(level.Child("start")?.Attribute("val"), 1);
            bool letters = format is "upperLetter" or "lowerLetter" or "upperRoman" or "lowerRoman" or "ordinal";
            var bare = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] == '%' && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))
                {
                    i++;
                }
                else
                {
                    bare.Append(text[i]);
                }
            }

            if (!letters && !bare.ToString().Any(char.IsLetterOrDigit))
            {
                if (format == "bullet")
                {
                    continue;
                }

                if (text.Length == 0)
                {
                    continue;
                }
            }

            int from = Math.Max(0, start);
            int to = Math.Min(from + last, from + MaximumLabelValue);
            for (int value = from; value < to; value++)
            {
                string number = Format(format, value);
                var label = new StringBuilder();
                for (int i = 0; i < text.Length; i++)
                {
                    if (text[i] == '%' && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))
                    {
                        label.Append(number);
                        i++;
                    }
                    else
                    {
                        label.Append(text[i]);
                    }
                }

                if (label.Length > 0)
                {
                    facts.WordLabels.Add(label.ToString());
                }
            }
        }
    }

    // ECMA-376 Part 1 17.18.59: the number formats whose result is made of letters.
    private static string Format(string format, int value)
    {
        switch (format)
        {
            case "upperLetter" or "lowerLetter":
                if (value < 1)
                {
                    return string.Empty;
                }

                // A start value in the file can be anything; a label is bounded as the labels the documents print are.
                string letters = new((char)((format == "upperLetter" ? 'A' : 'a') + ((value - 1) % 26)), Math.Min(((value - 1) / 26) + 1, 1000));
                return letters;
            case "upperRoman" or "lowerRoman":
                var sb = new StringBuilder();
                int rest = value;
                if (rest > 32767)
                {
                    return value.ToString(CultureInfo.InvariantCulture);
                }

                foreach ((int n, string roman) in (ReadOnlySpan<(int, string)>)[(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")])
                {
                    while (rest >= n)
                    {
                        sb.Append(roman);
                        rest -= n;
                    }
                }

                return format == "upperRoman" ? sb.ToString() : sb.ToString().ToLowerInvariant();
            case "ordinal":
                string suffix = (value % 100) is 11 or 12 or 13 ? "th" : (value % 10) switch { 1 => "st", 2 => "nd", 3 => "rd", _ => "th" };
                return value.ToString(CultureInfo.InvariantCulture) + suffix;
            default:
                return value.ToString(CultureInfo.InvariantCulture);
        }
    }

    private static void AddAutoNumbers(HashSet<string> labels, string type, int start)
    {
        string format = type.StartsWith("alphaUc", StringComparison.Ordinal) ? "upperLetter"
            : type.StartsWith("alphaLc", StringComparison.Ordinal) ? "lowerLetter"
            : type.StartsWith("romanUc", StringComparison.Ordinal) ? "upperRoman"
            : type.StartsWith("romanLc", StringComparison.Ordinal) ? "lowerRoman" : "decimal";
        for (int value = start; value < start + 52; value++)
        {
            string n = Format(format, value);
            labels.Add(type.EndsWith("ParenBoth", StringComparison.Ordinal) ? "(" + n + ")"
                : type.EndsWith("ParenR", StringComparison.Ordinal) ? n + ")"
                : type.EndsWith("Period", StringComparison.Ordinal) ? n + "." : n);
        }
    }

    private static void CollectCellFormats(CheckNode root, CheckPackageFacts facts)
    {
        Dictionary<int, string> codes = facts._codes;
        foreach (CheckNode f in root.Child("numFmts")?.Elements ?? [])
        {
            if (f.Attribute("formatCode") is { } code)
            {
                codes[Number(f.Attribute("numFmtId"), -1)] = code;
            }
        }

        foreach (CheckNode xf in root.Child("cellXfs")?.Elements ?? [])
        {
            int id = Number(xf.Attribute("numFmtId"), 0);
            string? code = codes.GetValueOrDefault(id) ?? NumberFormat.GetBuiltInCode(id);
            facts.CellFormats.Add(code is not null && NumberFormat.TryParse(code, out NumberFormat? format, out _) ? format : null);
            facts.CellDoubts.Add(CheckShownFormat.Doubt(id, codes.GetValueOrDefault(id)));
        }

        foreach (CheckNode dxf in root.Child("dxfs")?.Elements ?? [])
        {
            facts.DifferentialFormats.Add(dxf.Child("numFmt")?.Attribute("formatCode"));
        }
    }

    // The text of a shared or inline string as the cell shows it: its runs, without phonetic guides.
    public static string RichText(CheckNode item)
    {
        var sb = new StringBuilder();
        foreach (CheckNode c in item.Elements)
        {
            if (c.Name == "t")
            {
                sb.Append(c.OwnText());
            }
            else if (c.Name == "r")
            {
                sb.Append(c.Child("t")?.OwnText());
            }
        }

        return sb.ToString();
    }

    // ECMA-376 Part 1 22.9.2.19: _xHHHH_ stands for the character with that number.
    public static string Unescape(string text) => text.Contains("_x", StringComparison.Ordinal)
        ? System.Text.RegularExpressions.Regex.Replace(text, "_x([0-9A-Fa-f]{4})_", static m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString(), System.Text.RegularExpressions.RegexOptions.None, TimeSpan.FromSeconds(1))
        : text;

    public static int Number(string? value, int otherwise) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ? n : otherwise;
}
