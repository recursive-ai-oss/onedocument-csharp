using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Schema;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// A redacted file has to open. Our test files are redacted with broad and narrow plans, and what the redaction wrote is held
// against the pinned schemas and the rules applications add to them; only what the same file without a match does not have counts.
public class OpenableOutputTests
{
    private static readonly string Root = Path.GetFullPath(Path.Combine(Path.GetDirectoryName(Here())!, "../.."));
    private static readonly Lazy<XmlSchemaSet> Schemas = new(Load);

    private static string Here([CallerFilePath] string here = "") => here;

    private static XmlSchemaSet Load()
    {
        var set = new XmlSchemaSet { XmlResolver = new LocalSchemas(Path.Combine(Root, "tools/validate/stubs")) };
        set.ValidationEventHandler += static (_, e) => Assert.True(e.Severity == XmlSeverityType.Warning, e.Message);
        foreach (string file in Directory.GetFiles(Path.Combine(Root, "schemas/ecma376/transitional"), "*.xsd")
            .Concat(Directory.GetFiles(Path.Combine(Root, "schemas/ecma376/opc"), "*.xsd")).Order(StringComparer.Ordinal))
        {
            set.Add(null, file);
        }

        set.Compile();
        Assert.True(set.GlobalElements.Contains(new XmlQualifiedName("worksheet", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")));
        return set;
    }

    // The schemas name the Dublin Core ones by their web address; nothing is fetched.
    private sealed class LocalSchemas(string stubs) : XmlUrlResolver
    {
        public override Uri ResolveUri(Uri? baseUri, string? relativeUri)
        {
            Uri uri = base.ResolveUri(baseUri, relativeUri);
            return uri.IsFile ? uri : new Uri(Path.Combine(stubs, uri.Segments[^1]));
        }
    }

    public static TheoryData<string> Files()
    {
        var data = new TheoryData<string>();
        foreach (string folder in new[] { "charts", "pivots", "redaction", "inspect", "accessibility", "templates/xlsx", "templates/contentcontrols", "authoring", "ods", "odf" })
        {
            string path = Path.Combine(Root, "testdata", folder);
            if (!Directory.Exists(path))
            {
                continue;
            }

            foreach (string file in Directory.GetFiles(path, "*", SearchOption.AllDirectories).Order(StringComparer.Ordinal))
            {
                if (Path.GetExtension(file) is ".xlsx" or ".docx" or ".pptx" or ".ods")
                {
                    data.Add(Path.GetRelativePath(Root, file).Replace('\\', '/'));
                }
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(Files))]
    public void ARedactedCopyHasNoFaultTheOriginalDoesNot(string relative)
    {
        string path = Path.Combine(Root, relative);
        byte[] input = File.ReadAllBytes(path);
        var plans = new List<(string Name, Action<RedactionPlan> Add)>
        {
            ("digits", static p => p.Matches.Add(RedactionMatch.Pattern("[0-9]{2,}"))),
            ("digit", static p => p.Matches.Add(RedactionMatch.Pattern("[0-9]"))),
            ("letters", static p => p.Matches.Add(RedactionMatch.Pattern("[A-Za-z]{5,}"))),
            ("everything", static p => p.Matches.Add(RedactionMatch.Pattern("[^ ]+"))),
        };

        byte[]? original = Redacted(input, static p => p.Matches.Add(RedactionMatch.Literal("zzqqnomatch")));
        Assert.SkipWhen(original is null, "not a file redaction opens");
        if (relative.EndsWith(".xlsx", StringComparison.Ordinal) || relative.EndsWith(".ods", StringComparison.Ordinal))
        {
            using var workbook = RecursiveAI.OneDocument.Spreadsheets.Workbook.Open(path);
            string sheet = workbook.Sheets[0].Name;
            foreach (string range in (string[])["A1:C1", "B1:B20", "A1:Z200"])
            {
                plans.Add((range, p => p.Regions.Add(new CellRangeRegion(sheet, range))));
            }
        }

        Dictionary<string, List<string>> before = Faults(original!);
        var added = new List<string>();
        foreach ((string name, Action<RedactionPlan> add) in plans)
        {
            if (Redacted(input, add) is not { } output)
            {
                continue;
            }

            foreach ((string part, List<string> faults) in Faults(output))
            {
                var known = new List<string>(before.GetValueOrDefault(part) ?? []);
                added.AddRange(faults.Where(f => !known.Remove(f)).Select(f => $"{name} {part}: {f}"));
            }
        }

        Assert.True(added.Count == 0, string.Join('\n', added.Take(20)));
    }

    [Fact]
    public void TheCheckSeesTheFaultsItLooksFor()
    {
        byte[] bad = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\" s=\"x\"><v>1</v></c></row>",
            sheets: "<sheet name=\"Sheet1\" sheetId=\"2\" r:id=\"rId1\"/>");
        List<string> faults = [.. Faults(bad).Values.SelectMany(static f => f)];
        Assert.Contains(faults, static f => f.Contains("value is not valid", StringComparison.Ordinal) || f.Contains("'s'", StringComparison.Ordinal));
        Assert.Contains(faults, static f => f.Contains("two entries of sheets", StringComparison.Ordinal));
    }

    private static byte[]? Redacted(byte[] input, Action<RedactionPlan> add)
    {
        var plan = new RedactionPlan();
        add(plan);
        try
        {
            using var output = new MemoryStream();
            using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
            file.Redact(plan, output);
            return output.ToArray();
        }
        catch (OfficeException)
        {
            return null;
        }
    }

    // Faults per part, without the values they quote, so a changed value in an already faulty place is not a new fault.
    internal static Dictionary<string, List<string>> Faults(byte[] package)
    {
        var all = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in zip.Entries)
        {
            if (!entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && !entry.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var faults = new List<string>();
            XDocument document;
            using (Stream stream = entry.Open())
            {
                document = XDocument.Load(stream);
            }

            Rules(document.Root!, faults);
            XName name = document.Root!.Name;
            if (Schemas.Value.GlobalElements.Contains(new XmlQualifiedName(name.LocalName, name.NamespaceName)))
            {
                Preprocess(document.Root);
                document.Validate(Schemas.Value, (_, e) => faults.Add(Regex.Replace(e.Message.Split("List of possible elements")[0], "'[^']*' is (not a valid|an invalid)", "value is not valid")));
            }

            all[entry.FullName] = faults;
        }

        return all;
    }

    // ECMA-376 Part 3: what a reader of these schemas alone sees.
    private static void Preprocess(XElement element)
    {
        const string mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        var ignorable = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement e in element.DescendantsAndSelf())
        {
            foreach (string prefix in ((string?)e.Attribute(XName.Get("Ignorable", mc)) ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                if (e.GetNamespaceOfPrefix(prefix) is { } ns)
                {
                    ignorable.Add(ns.NamespaceName);
                }
            }
        }

        ignorable.RemoveWhere(n => Schemas.Value.Contains(n));
        while (element.Descendants(XName.Get("AlternateContent", mc)).FirstOrDefault() is { } alternate)
        {
            alternate.ReplaceWith(alternate.Element(XName.Get("Fallback", mc))?.Nodes());
        }

        element.Descendants().Where(e => ignorable.Contains(e.Name.NamespaceName)).ToList().ForEach(static e => e.Remove());
        element.DescendantsAndSelf().Attributes()
            .Where(a => !a.IsNamespaceDeclaration && (a.Name.NamespaceName == mc || ignorable.Contains(a.Name.NamespaceName))).ToList().ForEach(static a => a.Remove());
    }

    // What the schemas do not say: number caches hold numbers, and names that must differ do.
    private static void Rules(XElement root, List<string> faults)
    {
        foreach (XElement e in root.DescendantsAndSelf())
        {
            string local = e.Name.LocalName;
            if (local == "pt" && e.Parent!.Name.LocalName is "numCache" or "numLit"
                && !double.TryParse(e.Elements().FirstOrDefault()?.Value, System.Globalization.CultureInfo.InvariantCulture, out _))
            {
                faults.Add("a number cache holds no number");
            }

            string? item = local switch
            {
                "cacheFields" or "dataFields" or "tableColumns" or "sheets" or "cellStyles" => "name",
                "sharedItems" => "v",
                _ => null,
            };
            if (item is not null && e.Elements().Select(c => ((string?)c.Attribute(item))?.ToUpperInvariant()).Where(static v => v is not null).GroupBy(static v => v).Any(static g => g.Count() > 1))
            {
                faults.Add("two entries of " + local + " have one " + item);
            }

            // Formulas and number formats are small languages: what is left of one has to read as one.
            if (local is "f" or "formula" or "formula1" or "formula2" or "definedName" or "calculatedColumnFormula" or "totalsRowFormula"
                && !e.HasElements && e.Value.Length > 0 && !FormulaParser.TryParse(e.Value, out _, out _))
            {
                faults.Add("a formula does not parse");
            }

            string? format = local == "formatCode" ? e.Value : (string?)e.Attribute("formatCode");
            if (format is not null && (format.Contains('\u2588', StringComparison.Ordinal) || format.Contains("REDACTED", StringComparison.Ordinal)))
            {
                faults.Add("a number format holds a mark");
            }

            if (local == "Anchor" && e.Value.Contains('\u2588', StringComparison.Ordinal))
            {
                faults.Add("a VML anchor holds a mark");
            }

            if (local == "sheets" && e.Elements().Any(static s => ((string?)s.Attribute("name"))?.Length > 31))
            {
                faults.Add("a sheet name is longer than 31 characters");
            }
        }
    }
}
