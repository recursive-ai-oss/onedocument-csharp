using System.Globalization;
using System.Linq;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Spreadsheets;

/// <summary>One object of a sheet's drawing: what it is, where it is anchored, and its anchor and shape elements.</summary>
internal readonly record struct DrawingObject(string Kind, string Place, MarkupNode Anchor, MarkupNode Shape);

/// <summary>Reads the objects of a sheet's DrawingML part (ECMA-376 Part 1 §20.5), for the formats that cannot hold all of them.</summary>
internal static class DrawingObjects
{
    public static List<DrawingObject> Read(Workbook workbook, Worksheet sheet)
    {
        var list = new List<DrawingObject>();
        if (sheet.PartName is null)
        {
            return list;
        }

        string name = sheet.Name;
        if (name.Any(c => !char.IsLetterOrDigit(c) && c != '_'))
        {
            name = "'" + name.Replace("'", "''", StringComparison.Ordinal) + "'";
        }

        foreach (Relationship rel in workbook.Package.GetRelationships(sheet.PartName))
        {
            if (!rel.Type.EndsWith("/drawing", StringComparison.Ordinal) || !OpcPackage.TryResolveTarget(sheet.PartName, rel, out PartUri target)
                || workbook.Package.FindPart(target.ToString()) is not { } part)
            {
                continue;
            }

            try
            {
                MarkupDocument document = MarkupDocument.Parse(part.GetBytes(), workbook.OpenContext, part.Name);
                foreach (MarkupNode anchor in document.Root.ChildElements)
                {
                    MarkupNode shape = default;
                    foreach (MarkupNode c in anchor.ChildElements)
                    {
                        if (c.LocalNameString is "sp" or "grpSp" or "cxnSp" or "pic" or "graphicFrame" or "contentPart" or "AlternateContent")
                        {
                            shape = c;
                            break;
                        }
                    }

                    list.Add(new DrawingObject(KindOf(shape), name + Place(anchor), anchor, shape));
                }
            }
            catch (OfficeException)
            {
                list.Add(new DrawingObject("drawing that could not be read", name, default, default));
            }
        }

        return list;
    }

    public static MarkupNode Child(MarkupNode node, string local)
    {
        if (!node.IsNull)
        {
            foreach (MarkupNode c in node.ChildElements)
            {
                if (c.LocalNameString == local)
                {
                    return c;
                }
            }
        }

        return default;
    }

    public static int Number(MarkupNode node, string local) =>
        int.TryParse(Child(node, local) is { IsNull: false } c ? c.InnerText : null, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ? n : 0;

    private static string Place(MarkupNode anchor)
    {
        MarkupNode from = Child(anchor, "from");
        if (from.IsNull)
        {
            return " (no anchor)";
        }

        int column = Number(from, "col") + 1;
        int row = Number(from, "row") + 1;
        return column is >= 1 and <= CellAddress.MaxColumns && row is >= 1 and <= CellAddress.MaxRows ? "!" + new CellAddress(row, column).ToString() : " (no anchor)";
    }

    private static string KindOf(MarkupNode shape) => shape.IsNull ? "object" : shape.LocalNameString switch
    {
        "sp" => Child(Child(shape, "nvSpPr"), "cNvSpPr") is { IsNull: false } c && c.GetAttribute("txBox") is "1" or "true" ? "text box" : "shape",
        "grpSp" => "group",
        "cxnSp" => "connector or line",
        "pic" => "picture",
        "graphicFrame" => Child(Child(shape, "graphic"), "graphicData") is { IsNull: false } data && Child(data, "chart") is { IsNull: false } ? "chart" : "diagram or frame",
        "contentPart" => "ink",
        _ => "shape",
    };
}
