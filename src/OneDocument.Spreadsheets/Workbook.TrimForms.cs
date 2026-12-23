using System;
using System.Buffers;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Markup.Xml;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Xlsb;

namespace RecursiveAI.OneDocument.Spreadsheets;

// Formulas in SpreadsheetML output. The model keeps a formula as it was typed; the parts about to be written as SpreadsheetML get
// the form Excel stores (see FileFormulas and TrimFunctions). The other formats have their own handling, so the typed text is put
// back before the next commit. Parts nobody edited are never touched, and neither is a formula the file already held, apart from
// its trim references and [@Column], which no file may hold: it may call a function of the user's own that has the name of a newer one.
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

    private void WriteTrimReferencesAsFunctions(bool thisRowOnly = false)
    {
        foreach (IPackagePart part in Package.Parts.ToList())
        {
            if (part.IsUntouched || !HoldsFormulas(part))
            {
                continue;
            }

            ReadOnlyMemory<byte> bytes = part.GetBytes();
            if (thisRowOnly ? bytes.Span.IndexOf("[@"u8) < 0 : !FileFormulas.MayNeedChange(bytes.Span))
            {
                continue;
            }

            byte[] typed = bytes.ToArray();
            if (InFileForm(part, typed, thisRowOnly) is { } written)
            {
                part.SetBytes(written);
                (_trimForms ??= []).Add((part.Name, typed, written));
            }
        }
    }

    // The part with its formulas as a file holds them, or null when nothing has to change. The cells of a sheet can be very many, so
    // they are read one after another and replaced in the bytes; only what is around them is parsed as a tree.
    private byte[]? InFileForm(IPackagePart part, byte[] typed, bool thisRowOnly)
    {
        HashSet<(string, string?, string)>? original = null;
        Worksheet? sheet = _sheets.FirstOrDefault(s => string.Equals(s.PartName, part.Name, StringComparison.OrdinalIgnoreCase));
        string? Stored(string element, string? owner, string text, MarkupNode? node)
        {
            if (thisRowOnly && !FileFormulas.MayNeedTable(text))
            {
                return null;
            }

            string? table = FileFormulas.MayNeedTable(text) ? TableAround(sheet, owner, node) : null;
            string written = FileFormulas.ToFileForm(text, Limits, table);
            if (written == text)
            {
                return null;
            }

            original ??= OriginalFormulas(part);
            if (original.Contains((element, owner, text)) || original.Contains((element, null, text)))
            {
                written = FileFormulas.ToFileForm(text, Limits, table, loaded: true);
            }

            return written == text ? null : written;
        }

        var cells = new List<(int Start, int End, string Written)>();
        (int start, int end) = ReadCellFormulas(part, typed, (cell, text, from, to) =>
        {
            if (Stored("f", cell, text, null) is { } written)
            {
                cells.Add((from, to, written));
            }
        });

        byte[] around = start < 0 ? typed : [.. typed.AsSpan(0, start), .. typed.AsSpan(end)];
        byte[]? rewritten = null;
        if (FileFormulas.MayNeedChange(around))
        {
            MarkupDocument doc = MarkupDocument.Parse(around, OpenContext, part.Name);
            bool changed = false;
            CollectFormulas(doc.Root, (node, attribute, text) =>
            {
                (string element, string? owner) = Place(node);
                if (Stored(element, owner, text, node) is { } written)
                {
                    if (attribute)
                    {
                        node.SetAttribute("val", written);
                    }
                    else
                    {
                        node.SetText(written);
                    }

                    changed = true;
                }
            });
            rewritten = changed ? doc.ToArray() : null;
        }

        if (cells.Count == 0 && (rewritten is null || start < 0))
        {
            return rewritten;
        }

        rewritten ??= around;
        (int split, _) = start < 0 ? (rewritten.Length, 0) : ReadCellFormulas(part, rewritten, static (_, _, _, _) => { });
        var output = new ArrayBufferWriter<byte>(typed.Length + (cells.Count * 8) + 256);
        output.Write(rewritten.AsSpan(0, split));
        int at = start;
        foreach ((int from, int to, string written) in cells)
        {
            output.Write(typed.AsSpan(at, from - at));
            output.Write(Encoding.UTF8.GetBytes(written.Replace("&", "&amp;", StringComparison.Ordinal).Replace("<", "&lt;", StringComparison.Ordinal)
                .Replace(">", "&gt;", StringComparison.Ordinal).Replace("\r", "&#13;", StringComparison.Ordinal)));
            at = to;
        }

        if (start >= 0)
        {
            output.Write(typed.AsSpan(at, end - at));
        }

        output.Write(rewritten.AsSpan(split));
        return output.WrittenSpan.ToArray();
    }

    // The name of the table a formula sits in: the table part that holds it, the table around its cell, or the one table around all
    // the cells a conditional format or validation covers. Null outside every table.
    private static string? TableAround(Worksheet? sheet, string? cell, MarkupNode? node)
    {
        string? ranges = null;
        if (node is { } formula)
        {
            for (MarkupNode up = formula.Parent; !up.IsNull && ranges is null; up = up.Parent)
            {
                if (up.LocalNameString == "table")
                {
                    return up.GetAttribute("displayName") ?? up.GetAttribute("name");
                }

                ranges = up.LocalNameString is "conditionalFormatting" or "dataValidation" ? up.GetAttribute("sqref") : null;
            }
        }

        ranges ??= cell;
        if (sheet is null || ranges is null)
        {
            return null;
        }

        var covered = new List<CellRange>();
        foreach (string one in ranges.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (!CellRange.TryParse(one, out CellRange range))
            {
                return null;
            }

            covered.Add(range);
        }

        return covered.Count == 0 ? null : sheet.Tables.FirstOrDefault(t => covered.TrueForAll(r =>
            t.Range.Contains(r.TopLeft) && t.Range.Contains(r.BottomRight)))?.DisplayName;
    }

    // Calls found for the text of each cell formula that may have to change, with the bytes it takes up, and returns where the content of sheetData starts
    // and ends; (-1, -1) for a part without one, or in an encoding other than UTF-8, which is then parsed as a whole.
    private (int Start, int End) ReadCellFormulas(IPackagePart part, byte[] bytes, Action<string?, string, int, int> found)
    {
        if (bytes.Length < 2 || bytes[0] is 0 or 0xFE or 0xFF || bytes[1] == 0)
        {
            return (-1, -1);
        }

        using var reader = new MarkupReader(bytes, OpenContext, part.Name);
        int shift = -1;
        int Offset()
        {
            // The offsets may or may not count a byte order mark; the first tag shows which.
            return (int)reader.TokenOffset + shift;
        }

        int start = -1, end = -1, sheetData = -1, cellDepth = -1;
        // The cell's address, made into a string only for a formula that is looked at.
        byte[] cell = new byte[16];
        int cellLength = 0;
        byte[] text = new byte[256];
        while (reader.Read())
        {
            if (shift < 0 && reader.Kind is XmlTokenKind.StartElement or XmlTokenKind.EmptyElement)
            {
                shift = bytes[(int)reader.TokenOffset] == '<' ? 0 : 3;
            }

            if (reader.Kind == XmlTokenKind.StartElement)
            {
                if (sheetData < 0 && reader.Depth == 1 && reader.LocalName.SequenceEqual("sheetData"u8))
                {
                    sheetData = reader.Depth;
                    start = Offset() + reader.Raw.Length;
                }
                else if (sheetData >= 0 && end < 0 && reader.LocalName.SequenceEqual("c"u8))
                {
                    cellDepth = reader.Depth;
                    cellLength = 0;
                    foreach (XmlAttributeToken a in reader.Attributes)
                    {
                        if (a.Prefix.Length == 0 && a.LocalName.SequenceEqual("r"u8) && a.RawValue.Length <= cell.Length)
                        {
                            a.RawValue.CopyTo(cell);
                            cellLength = a.RawValue.Length;
                        }
                    }
                }
                else if (cellDepth >= 0 && reader.Depth == cellDepth + 1 && reader.LocalName.SequenceEqual("f"u8))
                {
                    int from = Offset() + reader.Raw.Length;
                    int length = SheetReader.ReadTextInto(reader, ref text);
                    if (length > 0 && FileFormulas.MayNeedChange(text.AsSpan(0, length)))
                    {
                        found(cellLength == 0 ? null : Encoding.UTF8.GetString(cell, 0, cellLength), Encoding.UTF8.GetString(text, 0, length), from, Offset());
                    }
                }
            }
            else if (reader.Kind == XmlTokenKind.EndElement)
            {
                if (reader.Depth == cellDepth)
                {
                    cellDepth = -1;
                }
                else if (reader.Depth == sheetData && end < 0)
                {
                    end = Offset();
                }
            }
        }

        return end < 0 ? (-1, -1) : (start, end);
    }

    // The formulas the part held when it was read, by the element and the cell or name that holds each.
    private HashSet<(string, string?, string)> OriginalFormulas(IPackagePart part)
    {
        var found = new HashSet<(string, string?, string)>();
        if (part is not IOriginalContent source || !source.TryGetOriginal(out ReadOnlyMemory<byte> content) || !FileFormulas.MayNeedChange(content.Span))
        {
            return found;
        }

        byte[] bytes = content.ToArray();
        (int start, int end) = ReadCellFormulas(part, bytes, (cell, text, _, _) => found.Add(("f", cell, text)));
        byte[] around = start < 0 ? bytes : [.. bytes.AsSpan(0, start), .. bytes.AsSpan(end)];
        CollectFormulas(MarkupDocument.Parse(around, OpenContext, part.Name).Root, (node, _, text) =>
        {
            (string element, string? owner) = Place(node);
            found.Add((element, owner, text));
        });
        return found;
    }

    private static (string Element, string? Owner) Place(MarkupNode node)
    {
        string name = node.LocalNameString;
        return (name, name == "f" && node.Parent.LocalNameString == "c" ? node.Parent.GetAttribute("r") : name == "definedName" ? node.GetAttribute("name") : null);
    }

    private bool HoldsFormulas(IPackagePart part) =>
        string.Equals(part.Name, MainPartName, StringComparison.OrdinalIgnoreCase)
        || string.Equals(part.ContentType, XlsbBook.SheetXmlType, StringComparison.OrdinalIgnoreCase)
        || part.ContentType.EndsWith(".table+xml", StringComparison.OrdinalIgnoreCase)
        || part.ContentType.EndsWith("macrosheet+xml", StringComparison.OrdinalIgnoreCase);

    // ECMA-376 Part 1 §18: the elements and the one attribute of a sheet, the workbook and a table that hold formula text, and the
    // xm:f element of the Excel 2009 extensions.
    private static void CollectFormulas(MarkupNode node, Action<MarkupNode, bool, string> found)
    {
        Nesting.Check();
        string name = node.LocalNameString;
        if (name == "cfvo" && node.GetAttribute("val") is { } value)
        {
            found(node, true, value);
        }

        bool formula = name is "formula" or "formula1" or "formula2" or "definedName" or "calculatedColumnFormula" or "totalsRowFormula"
            || (name == "f" && (node.Parent.LocalNameString == "c" || node.NamespaceUri == "http://schemas.microsoft.com/office/excel/2006/main"));
        if (formula && !node.ChildElements.Any())
        {
            found(node, false, node.InnerText);
            return;
        }

        foreach (MarkupNode child in node.ChildElements)
        {
            CollectFormulas(child, found);
        }
    }
}
