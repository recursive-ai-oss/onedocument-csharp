using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Redaction;

internal enum TypedText
{
    None,

    // A custom property value: becomes a text value.
    Variant,

    // An optional core property: is dropped.
    Property,
}

// Values that belong to the file format and not to its author: types, enumerations, numbers that place things, cell references,
// identifiers and the names of built-in definitions. Redaction never rewrites them, and the search for survivors does not count
// them, because changing one damages the file and no reader is shown it. A value counts only when it has the form the schema
// gives it, so text put where a number belongs is still redacted.
internal static partial class FormatValues
{
    // Built on first use: the generated declarations are in another file, whose fields may not be set yet when these are.
    private static readonly Lazy<Dictionary<string, Dictionary<string, int>>> Lookup = new(static () => Declarations.ToDictionary(
        static d => d.Namespace,
        static d => d.Entries.Split(';').Select(static e => e.Split('=')).ToDictionary(static e => e[0], static e => int.Parse(e[1], System.Globalization.CultureInfo.InvariantCulture), StringComparer.Ordinal),
        StringComparer.Ordinal));

    private static readonly Lazy<HashSet<string>[]> Sets = new(static () => [.. Enumerations.Select(static e => e.Split(' ').ToHashSet(StringComparer.Ordinal))]);

    private static Dictionary<string, Dictionary<string, int>> Table => Lookup.Value;

    // Attributes the schemas declare as plain strings although only the format or an application's engine reads them.
    private static readonly HashSet<string> Declared = new(StringComparer.Ordinal)
    {
        "ext/uri", "graphicData/uri", "Choice/Requires", "gd/name", "gd/fmla", "ClientData/ObjectType",
        "prSet/loTypeId", "prSet/qsTypeId", "prSet/csTypeId", "prSet/presName", "prSet/presStyleLbl", "prSet/presAssocID",
        "layoutDef/uniqueId", "styleDef/uniqueId", "colorsDef/uniqueId", "layoutNode/name", "forEach/name", "forEach/ref",
        "choose/name", "if/name", "else/name", "constr/forName", "constr/refForName", "styleLbl/name", "cat/type",
        "prSet/csCatId", "prSet/loCatId", "prSet/qsCatId", "fld/type", "dataModelExt/relId", "dataModelExt/minVer", "param/val",
    };

    // Is this attribute's value the format's own?
    public static bool IsAttribute(MarkupNode element, MarkupAttributeRef attribute, string value)
    {
        string local = Encoding.UTF8.GetString(attribute.LocalName);
        string name = element.LocalNameString;
        string space = Encoding.UTF8.GetString(element.NamespaceUriBytes);
        string own = Encoding.UTF8.GetString(attribute.NamespaceUriBytes);

        // A type name of the core properties or of XML Schema (xsi:type="dcterms:W3CDTF").
        if (local == "type" && own == "http://www.w3.org/2001/XMLSchema-instance")
        {
            return value is "dcterms:W3CDTF";
        }

        if (space.StartsWith("http://schemas.microsoft.com/office/webextensions/", StringComparison.Ordinal))
        {
            return WebExtension(name, local, value);
        }

        if (space.StartsWith("urn:schemas-microsoft-com:", StringComparison.Ordinal))
        {
            return Vml(local, value) || Matches(space, name, local, value) || own.Length > 0 && Matches(own, "*", local, value);
        }

        if (own.Length > 0 && own != space)
        {
            if (local == "lang" && own == "http://www.w3.org/XML/1998/namespace")
            {
                return Has(value, 'L');
            }

            return Matches(own, "*", local, value) || (Table.ContainsKey(space) && Matches(space, name, local, value))
                || name == "transition" && local == "dur" && Number(value);
        }

        if (!Table.ContainsKey(space) && !space.StartsWith("http://schemas.openxmlformats.org/markup-compatibility/", StringComparison.Ordinal))
        {
            return false; // custom XML and vocabularies that are not known are all content
        }

        if (Declared.Contains(name + "/" + local) || Matches(space, name, local, value))
        {
            return true;
        }

        return (name, local) switch
        {
            ("numFmt", "formatCode") => value == "General",

            // Word's compatibility settings, and the names applications are registered under.
            ("compatSetting", "name" or "uri" or "val") => RedactionSupport.Attr(element, "uri")?.StartsWith("http://schemas.microsoft.com/office/word", StringComparison.Ordinal) == true,
            ("oleObject" or "oleObj", "progId") => ProgramId(value),
            ("fileVersion", "appName") => value == "xl",
            ("fileVersion", "lastEdited" or "lowestEdited" or "rupBuild") => Number(value),

            // Built-in names the application defines: print areas and titles, and the table and pivot table styles.
            ("definedName", "name") => value.StartsWith("_xlnm.", StringComparison.Ordinal),
            ("tableStyleInfo" or "pivotTableStyleInfo", "name") or ("tableStyles", "defaultTableStyle" or "defaultPivotStyle") => BuiltInStyle(value),

            // The identifier of the data a content control is bound to.
            ("dataBinding", "storeItemID") => Has(value, 'G'),

            // A frame's size shares its name with the font size, which the schema gives as text there.
            ("sz" or "axisId", "val") => Number(value),
            ("series", "uniqueId") => Has(value, 'G'),

            // DrawingML geometry holds a number or the name of a guide.
            ("pt" or "arcTo" or "rect" or "ahXY" or "ahPolar" or "pos", _) => space.EndsWith("/drawingml/2006/main", StringComparison.Ordinal) && (Number(value) || value.Length <= 8 && value.All(char.IsAsciiLetterOrDigit)),
            _ => false,
        };
    }

    // VML ([MS-OI29500] and ECMA-376 Part 4) keeps geometry, styling and references in string attributes. A shape's id can be a
    // name its author gave it, so only the ids an application writes are the format's.
    private static bool Vml(string attribute, string value) => attribute switch
    {
        "id" or "spid" or "ShapeID" => value.StartsWith("_x0000_", StringComparison.Ordinal),
        "type" => value.StartsWith("#_x0000_", StringComparison.Ordinal),
        "path" or "coordsize" or "coordorigin" or "adj" or "textboxrect" or "connectlocs" => Geometry(value),
        "ProgID" => ProgramId(value),
        "arcsize" => Number(value),
        "style" or "eqn" or "fillcolor" or "strokecolor" or "strokeweight" or "ext" or "data" or "connecttype" or "relid" or "DrawAspect" or "ObjectID" or "anchorId" => true,
        _ => false,
    };

    // [MS-OWEXML]: how a task pane add-in is placed and which add-in it is. Its stored settings are content.
    private static bool WebExtension(string element, string attribute, string value) => (element, attribute) switch
    {
        ("taskpane", "dockstate") => value is "right" or "left" or "top" or "bottom" or "",
        ("taskpane", "visibility" or "locked") => Has(value, 'B'),
        ("taskpane", "width" or "row") => Number(value),
        ("webextension", "id") => Has(value, 'G'),
        ("webextension", "frozen") => Has(value, 'B'),
        ("reference", "storeType") => value is "OMEX" or "SPCatalog" or "SPApp" or "Exchange" or "FileSystem" or "Registry" or "ExCatalog" or "WOPICatalog",
        _ => false,
    };

    // Numbers, separators and the one- to three-letter commands of a VML path.
    private static bool Geometry(string value)
    {
        int letters = 0;
        foreach (char c in value)
        {
            letters = char.IsAsciiLetter(c) ? letters + 1 : 0;
            if (letters > 3)
            {
                return false;
            }
        }

        return true;
    }

    private static bool ProgramId(string value) =>
        value == "Package" || value.StartsWith("Excel.", StringComparison.Ordinal) || value.StartsWith("Word.", StringComparison.Ordinal)
        || value.StartsWith("PowerPoint.", StringComparison.Ordinal) || value.StartsWith("Equation.", StringComparison.Ordinal)
        || value.StartsWith("Visio.", StringComparison.Ordinal);

    private static bool BuiltInStyle(string value)
    {
        foreach (string prefix in (ReadOnlySpan<string>)["TableStyleLight", "TableStyleMedium", "TableStyleDark", "PivotStyleLight", "PivotStyleMedium", "PivotStyleDark"])
        {
            if (value.StartsWith(prefix, StringComparison.Ordinal) && value.Length > prefix.Length && value.AsSpan(prefix.Length).IndexOfAnyExceptInRange('0', '9') < 0)
            {
                return true;
            }
        }

        return false;
    }

    // Is the text of this element the format's own: a position, a count, a choice?
    public static bool IsText(MarkupNode element, string value)
    {
        string space = Encoding.UTF8.GetString(element.NamespaceUriBytes);
        string name = element.LocalNameString;
        if (name == "tableStyleId" && Has(value, 'G') || name == "trace" && space.EndsWith("/InkML", StringComparison.Ordinal) || IsCount(element))
        {
            return true;
        }

        if (name == "AppVersion" && space.EndsWith("extended-properties", StringComparison.Ordinal))
        {
            return Number(value);
        }

        // VML comment boxes and controls ([MS-OI29500]): where they sit, as lists of numbers.
        if (space == "urn:schemas-microsoft-com:office:excel" && name is "Anchor" or "Row" or "Column")
        {
            return value.All(static c => char.IsAsciiDigit(c) || c is ',' or ' ' or '-' || char.IsWhiteSpace(c));
        }

        return (name == "formatCode" && value == "General") || Matches(space, name, "#", value.Trim());
    }

    // Is this one of the fixed words the schemas give this attribute? For the final check, which knows elements by their names.
    public static bool IsFixedWord(string space, string element, string attributeSpace, string attribute, string value) =>
        attributeSpace.Length > 0 && attributeSpace != space ? IsEnumerated(attributeSpace, "*", attribute, value) : IsEnumerated(space, element, attribute, value);

    private static bool IsEnumerated(string space, string element, string attribute, string value) =>
        Table.TryGetValue(space, out Dictionary<string, int>? entries) && entries.TryGetValue(element + "/" + attribute, out int index)
        && Forms[index].Split(' ').Any(f => f[0] == 'E' && Is(value, f));

    // The part counts in docProps/app.xml (the HeadingPairs vector).
    private static bool IsCount(MarkupNode element)
    {
        if (element.LocalNameString != "i4")
        {
            return false;
        }

        for (MarkupNode n = element.Parent; !n.IsNull && n.Kind == MarkupNodeKind.Element; n = n.Parent)
        {
            if (n.LocalNameString == "HeadingPairs")
            {
                return true;
            }
        }

        return false;
    }

    // A date or time as XML Schema writes it, which a mark would make invalid.
    public static bool IsDateTime(string value) =>
        value.Length >= 10 && value[4] == '-' && value[7] == '-' && DateTime.TryParse(value, System.Globalization.CultureInfo.InvariantCulture, out _);

    // Properties whose value has a type: a custom property of a number, a boolean or a date, and the document's own dates.
    public static TypedText TypeOfText(MarkupNode element)
    {
        ReadOnlySpan<byte> space = element.NamespaceUriBytes;
        string name = element.LocalNameString;
        if (space.EndsWith("/docPropsVTypes"u8))
        {
            return name is "lpwstr" or "lpstr" or "bstr" or "variant" or "vector" or "array" or "blob" ? TypedText.None : TypedText.Variant;
        }

        return name is "created" or "modified" or "lastPrinted" or "revision"
            && (space.EndsWith("/dc/terms/"u8) || space.EndsWith("/metadata/core-properties"u8)) ? TypedText.Property : TypedText.None;
    }

    public static bool IsFormula(MarkupNode element) =>
        element.LocalNameString is "f" or "formula" or "formula1" or "formula2" or "definedName" or "calculatedColumnFormula" or "totalsRowFormula";

    // The characters of a formula that are its syntax. Text in quotes, sheet names, defined names and numbers are the author's.
    public static bool[] FormulaSyntax(string formula) => FormulaText.Syntax(formula);

    // The formula with its syntax blanked, for the search for survivors.
    public static string WithoutSyntax(string formula)
    {
        bool[] syntax = FormulaSyntax(formula);
        return string.Create(formula.Length, (formula, syntax), static (span, state) =>
        {
            for (int i = 0; i < span.Length; i++)
            {
                span[i] = state.syntax[i] ? '\u0001' : state.formula[i];
            }
        });
    }

    private static bool Matches(string space, string element, string attribute, string value)
    {
        if (!Table.TryGetValue(space, out Dictionary<string, int>? entries) || !entries.TryGetValue(element + "/" + attribute, out int index))
        {
            return false;
        }

        string[] forms = Forms[index].Split(' ');
        if (!forms.Contains("S"))
        {
            return forms.Any(f => Is(value, f));
        }

        string[] items = value.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return items.Length > 0 && items.All(item => forms.Any(f => f != "S" && Is(item, f)));
    }

    private static bool Is(string value, string form) => form[0] == 'E'
        ? Sets.Value[int.Parse(form.AsSpan(1), System.Globalization.CultureInfo.InvariantCulture)].Contains(value)
        : Has(value, form[0]);

    private static bool Has(string value, char form) => value.Length > 0 && form switch
    {
        'B' => value is "0" or "1" or "true" or "false" or "on" or "off",
        'N' => Number(value),
        'H' => value.Length <= 40 && value.All(char.IsAsciiHexDigit),
        'G' => value.Length == 38 && value[0] == '{' && value[^1] == '}' && Guid.TryParse(value, out _),
        'R' => Reference(value),
        'L' => Language(value),
        _ => false,
    };

    // An integer or decimal, with the unit or percent sign some attributes carry.
    private static bool Number(string value)
    {
        ReadOnlySpan<char> s = value;
        if (s is "INF" or "-INF" or "NaN")
        {
            return true;
        }

        if (s.Length > 2 && s[^2..] is "mm" or "cm" or "in" or "pt" or "pc" or "pi")
        {
            s = s[..^2];
        }
        else if (s.Length > 1 && s[^1] is '%' or 'f')
        {
            s = s[..^1];
        }

        return double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _);
    }

    // A1, $A$1, A:C, 3:7 and ranges of them.
    internal static bool Reference(string value)
    {
        foreach (string end in value.Split(':'))
        {
            int i = end.StartsWith('$') ? 1 : 0;
            int letters = i;
            while (i < end.Length && char.IsAsciiLetterUpper(end[i]))
            {
                i++;
            }

            if (i - letters > 3)
            {
                return false;
            }

            if (i < end.Length && end[i] == '$')
            {
                i++;
            }

            while (i < end.Length && char.IsAsciiDigit(end[i]))
            {
                i++;
            }

            if (i != end.Length || i == 0)
            {
                return false;
            }
        }

        return true;
    }

    // A language tag of short subtags, such as en-US or zh-Hans-CN.
    private static bool Language(string value)
    {
        // Old files write the language as its four hexadecimal digits ([MS-OI29500]).
        if (value.Length == 4 && value.All(char.IsAsciiHexDigit))
        {
            return true;
        }

        string[] parts = value.Split('-');
        return parts[0].Length is 2 or 3 or 1 && parts.All(static p => p.Length is > 0 and <= 8 && p.All(char.IsAsciiLetterOrDigit));
    }
}
