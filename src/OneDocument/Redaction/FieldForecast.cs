using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Redaction;

// Could updating a field show a match that is not in its stored result? Nothing is calculated: every text the field's instruction could give
// is taken in turn, and a literal is possible only if that text is part of it and the rest of it stands before and after the field in the
// paragraph, in order. That holds for every reading of the paragraph, since a reading only leaves characters out.
internal static class FieldForecast
{
    private const int MaxInstructions = 32;
    private const int MaxParagraph = 100_000;
    private const int MaxDepth = 16;
    private const int MaxFields = 1000;
    private const string Digits = "0123456789012345678901234567890123456789";

    private sealed class Field
    {
        // Text of the instruction, and the fields nested in it.
        public List<object> Instruction { get; } = [];

        public StringBuilder Result { get; } = new();

        public bool InResult { get; set; }

        public bool Nested { get; set; }

        public int Pieces { get; set; }

        public bool Inner { get; set; }

        public bool Open { get; set; } = true;

        public Paragraph? Paragraph { get; init; }

        public int Start { get; set; }

        public int End { get; set; }
    }

    private sealed class Paragraph
    {
        public StringBuilder Text { get; } = new();

        // A list number comes before the text, and it is not known here.
        public bool Numbered { get; set; }

        public bool TooLong { get; set; }
    }

    private sealed class Outputs
    {
        public HashSet<string> Texts { get; } = new(StringComparer.Ordinal);

        // A number picture: digits may stand on either side of its text.
        public bool Digits { get; set; }
    }

    public static IReadOnlyList<string> Unchecked(MarkupNode document, RedactionPlan plan)
    {
        var fields = new List<Field>();
        Read(document, new Paragraph(), [], fields);
        var types = new SortedSet<string>(StringComparer.Ordinal);
        bool patterns = plan.Matches.Any(static m => m.IsRegex);
        (string Text, bool Letters)[] literals = [.. plan.Matches.Where(static m => !m.IsRegex).Select(static m => (Fold(m.CanonicalText), m.PatternText.Any(char.IsLetter)))];
        var judged = new List<(Field Field, string Type, Outputs? Outputs)>();
        foreach (Field field in fields)
        {
            // A field inside another's instruction shows only through that one.
            if (field.Inner)
            {
                continue;
            }

            string instruction = Flat(field);
            string type = Type(instruction);

            // A picture with quoted text in it writes that text into the result.
            bool literalPicture = (instruction.Contains("\\#", StringComparison.Ordinal) || instruction.Contains("\\@", StringComparison.Ordinal)) && instruction.Contains('\'', StringComparison.Ordinal);
            bool button = field.Pieces > 1 && FieldText.Displayed(instruction) is not null;
            bool builds = field.Nested || literalPicture || button
                || type is "IF" or "QUOTE" or "SET" or "ASK" or "FILLIN" or "COMPARE" or "SYMBOL"
                || (type == "MERGEFIELD" && (instruction.Contains("\\b", StringComparison.Ordinal) || instruction.Contains("\\f", StringComparison.Ordinal)))
                // A formula gives a number, which can only be a match that is digits and punctuation, or that a pattern describes.
                || (type == "=" && (patterns || literals.Any(static l => !l.Letters)));
            if (!builds || type == "TOC")
            {
                continue;
            }

            if (patterns || button || field.Open || (type == "=" && literals.Any(static l => !l.Letters)))
            {
                types.Add(type.Length == 0 ? "?" : type);
            }

            judged.Add((field, type, field.Open ? null : Evaluate(field, 0)));
        }

        // What stands around a field may itself be another field's new result.
        foreach (IGrouping<Paragraph, (Field Field, string Type, Outputs? Outputs)> group in judged.Where(static j => j.Outputs is not null).GroupBy(static j => j.Field.Paragraph!))
        {
            Extend(group.Key, [.. group.OrderBy(static j => j.Field.End).Select(static j => (j.Field, j.Outputs!))]);
        }

        foreach ((Field field, string type, Outputs? outputs) in judged)
        {
            if (!field.Open && !patterns && Possible(field, type, outputs, literals))
            {
                types.Add(type.Length == 0 ? "?" : type);
            }
        }

        return [.. types];
    }

    // Writes each field's possible texts into its paragraph after its stored result, and moves the fields' places accordingly.
    private static void Extend(Paragraph paragraph, List<(Field Field, Outputs Outputs)> fields)
    {
        var text = new StringBuilder();
        string stored = paragraph.Text.ToString();
        // Each field's surroundings are read in turn; past these sizes they are taken as unknown.
        if (stored.Length > MaxParagraph || fields.Count > MaxFields)
        {
            paragraph.TooLong = true;
            return;
        }

        var starts = fields.Select(static f => f.Field.Start).ToList();
        var ends = fields.Select(static f => f.Field.End).ToList();
        int at = 0;
        for (int i = 0; i < fields.Count; i++)
        {
            text.Append(stored, at, ends[i] - at);
            at = ends[i];
            fields[i].Field.End = text.Length;
            string added = string.Concat(fields[i].Outputs.Texts);
            if (added.Length > MaxParagraph || text.Length > MaxParagraph)
            {
                added = string.Empty;
                paragraph.TooLong = true;
            }

            text.Append(added);

            // Fields beginning at or after this one's end move along by what was added.
            for (int k = 0; k < fields.Count; k++)
            {
                if (k != i && starts[k] >= ends[i])
                {
                    fields[k].Field.Start += added.Length;
                }
            }
        }

        text.Append(stored, at, stored.Length - at);
        paragraph.Text.Clear().Append(text);
    }

    private static bool Possible(Field field, string type, Outputs? outputs, (string Text, bool Letters)[] literals)
    {
        if (outputs is null || field.Paragraph is not { TooLong: false } paragraph || paragraph.Text.Length > MaxParagraph)
        {
            return true;
        }

        // A bookmark's value can be shown anywhere, so nothing is known of what stands around it.
        bool anywhere = type is "SET" or "ASK";
        string before = Fold(paragraph.Text.ToString(0, field.Start));
        int end = Math.Min(field.End + outputs.Texts.Sum(static t => t.Length), paragraph.Text.Length);
        string after = Fold(paragraph.Text.ToString(end, paragraph.Text.Length - end));
        if (outputs.Digits)
        {
            before += Digits;
            after = Digits + after;
        }

        foreach ((string literal, bool _) in literals)
        {
            int m = literal.Length;

            // The longest start of the literal that the text before can give, and the longest end that the text after can.
            int head = anywhere || paragraph.Numbered ? m : Head(literal, before);
            int tail = anywhere ? m : Tail(literal, after);
            foreach (string output in outputs.Texts.Append(string.Empty))
            {
                string c = Fold(output);
                if (c.Length == 0)
                {
                    // Nothing shown: what stands on the two sides joins.
                    if (!anywhere && head >= 1 && tail >= 1 && head + tail >= m)
                    {
                        return true;
                    }

                    continue;
                }

                if (c.Contains(literal, StringComparison.Ordinal))
                {
                    return true;
                }

                for (int at = literal.IndexOf(c, StringComparison.Ordinal); at >= 0; at = literal.IndexOf(c, at + 1, StringComparison.Ordinal))
                {
                    if (at <= head && m - at - c.Length <= tail)
                    {
                        return true;
                    }
                }

                for (int k = 1; k < Math.Min(c.Length, m); k++)
                {
                    // The output ends with the start of the literal, or starts with its end.
                    if ((m - k <= tail && c.AsSpan(c.Length - k).SequenceEqual(literal.AsSpan(0, k)))
                        || (m - k <= head && c.AsSpan(0, k).SequenceEqual(literal.AsSpan(m - k))))
                    {
                        return true;
                    }
                }
            }
        }

        return false;
    }

    private static int Head(string literal, string text)
    {
        int n = 0;
        foreach (char c in text)
        {
            if (n < literal.Length && literal[n] == c)
            {
                n++;
            }
        }

        return n;
    }

    private static int Tail(string literal, string text)
    {
        int n = 0;
        for (int i = text.Length - 1; i >= 0; i--)
        {
            if (n < literal.Length && literal[literal.Length - 1 - n] == text[i])
            {
                n++;
            }
        }

        return n;
    }

    private static string Fold(string text)
    {
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c != Typography.SoftHyphen)
            {
                sb.Append(char.ToUpperInvariant(Typography.Fold(c)));
            }
        }

        return sb.ToString();
    }

    // Every text the field could show, or null when that is not known.
    private static Outputs? Evaluate(Field field, int depth)
    {
        if (depth > MaxDepth)
        {
            return null;
        }

        var result = new Outputs();
        var instructions = new List<string> { string.Empty };
        foreach (object part in field.Instruction)
        {
            List<string> values;
            if (part is Field inner)
            {
                // What a nested field gives: known for these, or it is anything the document holds elsewhere.
                string type = Type(Flat(inner));
                if (type is not ("MERGEFIELD" or "PAGE" or "NUMPAGES" or "SECTIONPAGES" or "SECTION" or "MERGEREC" or "MERGESEQ" or "SEQ" or "=" or "DATE" or "TIME" or "SAVEDATE" or "CREATEDATE" or "PRINTDATE" or "QUOTE" or "IF" or "FILLIN" or "ASK" or "SET")
                    || Evaluate(inner, depth + 1) is not { } given)
                {
                    return null;
                }

                result.Digits |= given.Digits;
                values = [.. given.Texts.Append(inner.Result.ToString()).Append(string.Empty).Distinct(StringComparer.Ordinal)];
                if (type is "PAGE" or "NUMPAGES" or "SECTIONPAGES" or "SECTION" or "MERGEREC" or "MERGESEQ" or "SEQ" or "=")
                {
                    result.Digits = true;
                    foreach (char digit in "0123456789")
                    {
                        result.Texts.Add(digit.ToString());
                    }
                }
            }
            else
            {
                values = [(string)part];
            }

            if ((long)instructions.Count * values.Count > MaxInstructions)
            {
                return null;
            }

            instructions = [.. instructions.SelectMany(i => values.Select(v => i + v))];
        }

        foreach (string instruction in instructions)
        {
            if (!Collect(instruction, field.Result.ToString(), result))
            {
                return null;
            }
        }

        return result;
    }

    // Adds what one instruction, without nested fields, can show (ECMA-376 Part 1, fields).
    private static bool Collect(string instruction, string stored, Outputs into)
    {
        List<string> words = Words(instruction);
        if (words.Count == 0)
        {
            return true;
        }

        string type = words[0].ToUpperInvariant();
        var arguments = new List<string>();
        string? before = null;
        string? follows = null;
        for (int i = 1; i < words.Count; i++)
        {
            string word = words[i];
            if (word.Length < 2 || word[0] != '\\')
            {
                arguments.Add(word);
                continue;
            }

            string next = i + 1 < words.Count ? words[i + 1] : string.Empty;
            switch (char.ToLowerInvariant(word[1]))
            {
                case 'b':
                    before = next;
                    i++;
                    break;
                case 'f':
                    follows = next;
                    i++;
                    break;
                case 'd':
                    into.Texts.Add(next);
                    i++;
                    break;
                case '#':
                    into.Digits = true;
                    Picture(next, date: false, into);
                    i++;
                    break;
                case '@':
                    Picture(next, date: true, into);
                    i++;
                    break;
                case '*':
                    // Other formats spell a value in ways not worked out here; the case switches change nothing that is compared.
                    if (next.ToUpperInvariant() is not ("MERGEFORMAT" or "CHARFORMAT" or "UPPER" or "LOWER" or "CAPS" or "FIRSTCAP"))
                    {
                        return false;
                    }

                    i++;
                    break;
                default:
                    break;
            }
        }

        switch (type)
        {
            case "MERGEFIELD":
                string value = stored;
                foreach (string text in (string[])[before ?? string.Empty, follows ?? string.Empty, before + value, value + follows, before + follows, before + value + follows])
                {
                    into.Texts.Add(text);
                }

                return true;
            case "SKIPIF" or "NEXTIF" or "NEXT" or "PAGE" or "NUMPAGES" or "SECTIONPAGES" or "DATE" or "TIME" or "SAVEDATE" or "CREATEDATE" or "PRINTDATE":
                return true;
            case "SET" or "ASK":
                into.Texts.UnionWith(arguments.Skip(1));
                into.Texts.Add(string.Join(' ', arguments.Skip(1)));
                return true;
            case "SYMBOL":
                return arguments.Count > 0 && Symbol(arguments[0], into);
            default:
                into.Texts.UnionWith(arguments);
                into.Texts.Add(string.Concat(arguments));
                into.Texts.Add(string.Join(' ', arguments));
                return true;
        }
    }

    private static bool Symbol(string code, Outputs into)
    {
        bool hex = code.StartsWith("0x", StringComparison.OrdinalIgnoreCase);
        if (!int.TryParse(hex ? code.AsSpan(2) : code, hex ? NumberStyles.HexNumber : NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) || value is <= 0 or > 0xFFFF)
        {
            return false;
        }

        into.Texts.Add(((char)value).ToString());
        return true;
    }

    // The text a picture writes of its own: everything but the letters that stand for the value.
    private static void Picture(string picture, bool date, Outputs into)
    {
        string placeholders = date ? "dMyhHmsaApP" : "0#x";
        var text = new StringBuilder();
        bool quoted = false;
        foreach (char c in picture)
        {
            if (c == '\'')
            {
                quoted = !quoted;
            }
            else if (!quoted && placeholders.Contains(c))
            {
                Add();
            }
            else
            {
                text.Append(c);
            }
        }

        Add();

        void Add()
        {
            if (text.Length > 0)
            {
                into.Texts.Add(text.ToString());
                text.Clear();
            }
        }
    }

    // The words of an instruction: quoted text is one word, and \" inside it is a quote.
    private static List<string> Words(string instruction)
    {
        var words = new List<string>();
        var word = new StringBuilder();
        bool quoted = false;
        bool any = false;
        for (int i = 0; i < instruction.Length; i++)
        {
            char c = instruction[i];
            if (c == '\\' && i + 1 < instruction.Length && instruction[i + 1] is '"' or '\\' && quoted)
            {
                word.Append(instruction[++i]);
            }
            else if (c is '"' or '\u201C' or '\u201D')
            {
                quoted = !quoted;
                any = true;
                if (!quoted)
                {
                    Add();
                }
            }
            else if (!quoted && char.IsWhiteSpace(c))
            {
                Add();
            }
            else
            {
                word.Append(c);
                any = true;
            }
        }

        Add();
        return words;

        void Add()
        {
            if (any)
            {
                words.Add(word.ToString());
                word.Clear();
                any = false;
            }
        }
    }

    // The instruction with nested fields left out.
    private static string Flat(Field field) => string.Concat(field.Instruction.OfType<string>());

    private static string Type(string instruction)
    {
        string[] words = instruction.Split((char[]?)null, 2, StringSplitOptions.RemoveEmptyEntries);
        string type = words.Length == 0 ? string.Empty : words[0].ToUpperInvariant();
        return type.StartsWith('=') ? "=" : type;
    }

    private static void Read(MarkupNode parent, Paragraph paragraph, List<Field> open, List<Field> all)
    {
        Nesting.Check();
        for (MarkupNode c = parent.FirstChild; !c.IsNull; c = c.NextSibling)
        {
            if (c.Kind != MarkupNodeKind.Element)
            {
                continue;
            }

            NsKind ns = Ns.Classify(c.NamespaceUriBytes);
            bool word = ns == NsKind.Wml;
            string name = c.LocalNameString;
            if (word && name == "p")
            {
                var own = new Paragraph();
                Read(c, own, open, all);
                continue;
            }

            if (word && name == "numPr")
            {
                paragraph.Numbered = true;
            }
            else if (word && name == "fldChar")
            {
                string? type = RedactionSupport.Attr(c, "fldCharType");
                if (type == "begin")
                {
                    Begin(paragraph, open, all);
                }
                else if (open.Count > 0 && type == "separate")
                {
                    open[^1].InResult = true;
                }
                else if (open.Count > 0 && type == "end")
                {
                    End(paragraph, open);
                }
            }
            else if (word && name is "instrText" or "delInstrText")
            {
                if (open.Count > 0)
                {
                    open[^1].Instruction.Add(c.InnerText);
                    open[^1].Pieces++;
                }
            }
            else if (word && name == "fldSimple")
            {
                Field field = Begin(paragraph, open, all);
                field.Instruction.Add(RedactionSupport.Attr(c, "instr") ?? string.Empty);
                field.Pieces = 2;
                field.InResult = true;
                Read(c, paragraph, open, all);
                if (open.Count > 0 && open[^1] == field)
                {
                    End(paragraph, open);
                }
            }
            else if (name is "t" or "delText" or "tab" or "br" or "cr" or "noBreakHyphen" or "sym")
            {
                Say(paragraph, open, name switch
                {
                    "t" or "delText" => c.InnerText,
                    "tab" => "\t",
                    "noBreakHyphen" => "-",
                    "sym" => Sym(c),
                    _ => "\n",
                });
            }
            else
            {
                Read(c, paragraph, open, all);
            }
        }
    }

    private static string Sym(MarkupNode sym) =>
        int.TryParse(RedactionSupport.Attr(sym, "char"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int value) ? ((char)(value is >= 0xF000 and <= 0xF0FF ? value - 0xF000 : value)).ToString() : string.Empty;

    private static Field Begin(Paragraph paragraph, List<Field> open, List<Field> all)
    {
        var field = new Field { Paragraph = paragraph, Start = paragraph.Text.Length, Inner = open.Exists(static f => !f.InResult) };
        foreach (Field outer in open.Where(static f => !f.InResult))
        {
            outer.Nested = true;
        }

        if (open.Count > 0 && !open[^1].InResult)
        {
            open[^1].Instruction.Add(field);
        }

        open.Add(field);
        all.Add(field);
        return field;
    }

    private static void End(Paragraph paragraph, List<Field> open)
    {
        Field field = open[^1];
        open.RemoveAt(open.Count - 1);

        // A field whose result runs over a paragraph end is not placed in one paragraph, and stays open.
        if (ReferenceEquals(field.Paragraph, paragraph))
        {
            field.End = paragraph.Text.Length;
            field.Open = false;
        }
    }

    private static void Say(Paragraph paragraph, List<Field> open, string text)
    {
        bool instruction = false;
        foreach (Field field in open)
        {
            instruction |= !field.InResult;
            if (field.InResult)
            {
                field.Result.Append(text);
            }
        }

        if (!instruction)
        {
            paragraph.Text.Append(text);
        }
    }
}
