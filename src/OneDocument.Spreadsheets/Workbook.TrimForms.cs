using System.Linq;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Xlsb;

namespace RecursiveAI.OneDocument.Spreadsheets;

// Trim references in SpreadsheetML output. The model keeps a formula as it was typed; the parts about to be written as SpreadsheetML
// get the function form (see TrimFunctions). The other formats have their own handling, so the typed text is put back before the
// next commit. Parts nobody edited are never touched.
public sealed partial class Workbook
{
    private List<(string Part, byte[] Typed, byte[] Written)>? _trimForms;

    private void RestoreTypedTrimReferences()
    {
        if (_trimForms is null)
        {
            return;
        }

        foreach ((string name, byte[] typed, byte[] written) in _trimForms)
        {
            if (Package.FindPart(name) is { } part && part.GetBytes().Span.SequenceEqual(written))
            {
                part.SetBytes(typed);
            }
        }

        _trimForms = null;
    }

    private void WriteTrimReferencesAsFunctions()
    {
        foreach (IPackagePart part in Package.Parts.ToList())
        {
            if (part.IsUntouched || !HoldsFormulas(part))
            {
                continue;
            }

            ReadOnlyMemory<byte> bytes = part.GetBytes();
            if (!TrimFunctions.MayHaveOperator(bytes.Span))
            {
                continue;
            }

            byte[] typed = bytes.ToArray();
            MarkupDocument doc = MarkupDocument.Parse(typed, OpenContext, part.Name);
            if (RewriteTrimReferences(doc.Root))
            {
                byte[] written = doc.ToArray();
                part.SetBytes(written);
                (_trimForms ??= []).Add((part.Name, typed, written));
            }
        }
    }

    private bool HoldsFormulas(IPackagePart part) =>
        string.Equals(part.Name, MainPartName, StringComparison.OrdinalIgnoreCase)
        || string.Equals(part.ContentType, XlsbBook.SheetXmlType, StringComparison.OrdinalIgnoreCase)
        || part.ContentType.EndsWith(".table+xml", StringComparison.OrdinalIgnoreCase)
        || part.ContentType.EndsWith("macrosheet+xml", StringComparison.OrdinalIgnoreCase);

    // ECMA-376 Part 1 §18: the elements and the one attribute of a sheet, the workbook and a table that hold formula text, and the
    // xm:f element of the Excel 2009 extensions.
    private bool RewriteTrimReferences(MarkupNode node)
    {
        bool changed = false;
        string name = node.LocalNameString;
        if (name == "cfvo" && node.GetAttribute("val") is { } value && TrimFunctions.ToFileForm(value, Limits) is var converted && converted != value)
        {
            node.SetAttribute("val", converted);
            changed = true;
        }

        bool formula = name is "formula" or "formula1" or "formula2" or "definedName" or "calculatedColumnFormula" or "totalsRowFormula"
            || (name == "f" && (node.Parent.LocalNameString == "c" || node.NamespaceUri == "http://schemas.microsoft.com/office/excel/2006/main"));
        if (formula && !node.ChildElements.Any())
        {
            string text = node.InnerText;
            string written = TrimFunctions.ToFileForm(text, Limits);
            if (written != text)
            {
                node.SetText(written);
                changed = true;
            }

            return changed;
        }

        foreach (MarkupNode child in node.ChildElements)
        {
            changed |= RewriteTrimReferences(child);
        }

        return changed;
    }
}
