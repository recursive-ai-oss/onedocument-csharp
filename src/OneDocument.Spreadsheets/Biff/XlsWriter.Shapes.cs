using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.OfficeArt;
using static RecursiveAI.OneDocument.Spreadsheets.DrawingObjects;

namespace RecursiveAI.OneDocument.Spreadsheets.Biff;

// Text boxes and other shapes that hold text are written as BIFF8 drawing objects. Everything else in a drawing that this writer cannot
// hold is named, with its place, in the loss report.
internal sealed partial class XlsWriter
{
    private const int MaxTextRuns = 1000;
    private const int MaxPlaces = 20;

    // A drawing numbers its shapes from a block of 1,024, which its notes share.
    private const int MaxBoxes = 512;

    private sealed record BoxOut(int ShapeType, int ObjectType, int CmoFlags, int[] Anchor, int AnchorFlags, int ShapeFlags, byte[] Options, int OptionCount,
        string Text, List<(int Start, int Font)> Runs, int TextFlags, int Rotation);

    private readonly Dictionary<int, List<BoxOut>> _boxes = [];

    private List<BoxOut> Boxes(int si) => _boxes.TryGetValue(si, out List<BoxOut>? list) ? list : [];

    // Runs before the styles are frozen: the text brings its own fonts.
    private void CollectShapes()
    {
        var lost = new List<string>();
        long count = 0;
        var changed = new List<string>();
        long changes = 0;
        void Note(List<string> places, ref long n, string what)
        {
            n++;
            if (places.Count < MaxPlaces)
            {
                places.Add(what);
            }
        }

        for (int si = 0; si < _sheets.Count; si++)
        {
            _token.ThrowIfCancellationRequested();
            Worksheet ws = _sheets[si];
            var boxes = new List<BoxOut>();
            _boxes[si] = boxes;
            foreach (DrawingObject o in DrawingObjects.Read(_wb, ws))
            {
                // Pictures and charts have loss entries of their own.
                if (o.Kind is "picture" or "chart")
                {
                    continue;
                }

                var notes = new List<string>();
                if (o.Kind is "text box" or "shape" && o.Shape.LocalNameString == "sp" && (o.Kind == "text box" || HasText(o.Shape)) && boxes.Count < MaxBoxes && Box(ws, o, notes) is { } box)
                {
                    boxes.Add(box);
                    foreach (string what in notes.Distinct())
                    {
                        Note(changed, ref changes, what + " at " + o.Place);
                    }
                }
                else
                {
                    Note(lost, ref count, o.Kind + " at " + o.Place);
                }
            }
        }

        static string Join(List<string> places, long n) =>
            string.Join("; ", places) + (n > places.Count ? "; and " + (n - places.Count).ToString(CultureInfo.InvariantCulture) + " more" : string.Empty) + ".";

        if (count > 0)
        {
            _loss.Report("loss.drawing-shapes", "drawing shapes", count, "Not written: " + Join(lost, count));
        }

        if (changes > 0)
        {
            _loss.Report("loss.drawing-shape-details", "shape formatting", changes, "Shapes written with their text, but changed: " + Join(changed, changes));
        }
    }

    private static bool HasText(MarkupNode shape)
    {
        foreach (MarkupNode p in Child(shape, "txBody") is { IsNull: false } body ? body.ChildElements : default)
        {
            foreach (MarkupNode r in p.ChildElements)
            {
                if (r.LocalNameString is "r" or "fld" && Child(r, "t") is { IsNull: false } t && t.InnerText.Length > 0)
                {
                    return true;
                }
            }
        }

        return false;
    }

    // Null when the shape has no place on the BIFF8 grid.
    private BoxOut? Box(Worksheet ws, DrawingObject o, List<string> notes)
    {
        MarkupNode from = Child(o.Anchor, "from");
        MarkupNode to = Child(o.Anchor, "to");
        if (from.IsNull || to.IsNull)
        {
            return null;
        }

        int col1 = Number(from, "col"), row1 = Number(from, "row"), col2 = Number(to, "col"), row2 = Number(to, "row");
        if (col1 < 0 || row1 < 0 || col2 < col1 || row2 < row1 || col2 >= MaxColumns || row2 >= MaxRows)
        {
            return null;
        }

        int[] anchor =
        [
            col1, Part(Number(from, "colOff"), ColumnEmu(ws, col1), 1024), row1, Part(Number(from, "rowOff"), RowEmu(ws, row1), 256),
            col2, Part(Number(to, "colOff"), ColumnEmu(ws, col2), 1024), row2, Part(Number(to, "rowOff"), RowEmu(ws, row2), 256),
        ];
        static int Part(int offset, long size, int parts) => size <= 0 ? 0 : (int)Math.Clamp(((offset * (long)parts) + (size / 2)) / size, 0, parts - 1);

        MarkupNode shape = o.Shape;
        MarkupNode nv = Child(shape, "nvSpPr");
        MarkupNode properties = Child(shape, "spPr");
        MarkupNode style = Child(shape, "style");
        MarkupNode body = Child(shape, "txBody");
        MarkupNode bodyProperties = Child(body, "bodyPr");
        var options = new SortedDictionary<int, (uint Value, byte[]? Data)>();

        MarkupNode transform = Child(properties, "xfrm");
        if (!transform.IsNull && int.TryParse(transform.GetAttribute("rot"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int rot) && rot != 0)
        {
            options[ArtPropertyId.Rotation] = ((uint)(int)(rot / 60000.0 * 65536), null);
        }

        int shapeFlags = 0x00000A00; // fHaveAnchor, fHaveSpt ([MS-ODRAW] §2.2.40)
        if (!transform.IsNull && transform.GetAttribute("flipH") is "1" or "true")
        {
            shapeFlags |= (int)ArtShapeAttributes.FlipH;
        }

        if (!transform.IsNull && transform.GetAttribute("flipV") is "1" or "true")
        {
            shapeFlags |= (int)ArtShapeAttributes.FlipV;
        }

        foreach ((int id, string attribute) in new[] { (ArtPropertyId.TextLeft, "lIns"), (ArtPropertyId.TextTop, "tIns"), (ArtPropertyId.TextRight, "rIns"), (ArtPropertyId.TextBottom, "bIns") })
        {
            if (!bodyProperties.IsNull && int.TryParse(bodyProperties.GetAttribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out int inset))
            {
                options[id] = ((uint)Math.Max(0, inset), null);
            }
        }

        if (!bodyProperties.IsNull && bodyProperties.GetAttribute("wrap") == "none")
        {
            options[ArtPropertyId.WrapText] = (2, null);
        }

        if (!Child(bodyProperties, "spAutoFit").IsNull)
        {
            options[ArtPropertyId.TextBooleans] = (0x00020002, null);
        }

        // Fill and line: what the shape states, else what its style refers to (ECMA-376 Part 1 §20.5).
        StyleColor? fill = null;
        if (!Child(properties, "solidFill").IsNull)
        {
            fill = Color(Child(properties, "solidFill"), ArtPropertyId.FillOpacity, options, notes);
        }
        else if (!Child(properties, "gradFill").IsNull || !Child(properties, "blipFill").IsNull || !Child(properties, "pattFill").IsNull)
        {
            notes.Add("gradient, pattern or picture fill dropped");
        }
        else if (Child(properties, "noFill").IsNull && Child(style, "fillRef") is { IsNull: false } fillRef && fillRef.GetAttribute("idx") is not (null or "0"))
        {
            fill = Color(fillRef, ArtPropertyId.FillOpacity, options, notes);
        }

        options[ArtPropertyId.FillBooleans] = (fill is null ? 0x00100000u : 0x00100010u, null);
        if (fill is { } f)
        {
            options[ArtPropertyId.FillColor] = (ColorValue(f), null);
        }

        MarkupNode line = Child(properties, "ln");
        StyleColor? stroke = null;
        if (!Child(line, "solidFill").IsNull)
        {
            stroke = Color(Child(line, "solidFill"), ArtPropertyId.LineOpacity, options, notes);
        }
        else if (Child(line, "noFill").IsNull && Child(style, "lnRef") is { IsNull: false } lineRef && lineRef.GetAttribute("idx") is not (null or "0"))
        {
            stroke = Color(lineRef, ArtPropertyId.LineOpacity, options, notes);
        }

        options[ArtPropertyId.LineBooleans] = (stroke is null ? 0x00080000u : 0x00080008u, null);
        if (stroke is { } s)
        {
            options[ArtPropertyId.LineColor] = (ColorValue(s), null);
            if (int.TryParse(line.IsNull ? null : line.GetAttribute("w"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int width))
            {
                options[ArtPropertyId.LineWidth] = ((uint)Math.Max(0, width), null);
            }

            string? dash = Child(line, "prstDash") is { IsNull: false } d ? d.GetAttribute("val") : null;
            int dashing = dash switch
            {
                "sysDash" => 1, "sysDot" => 2, "sysDashDot" => 3, "sysDashDotDot" => 4, "dot" => 5, "dash" => 6, "lgDash" => 7,
                "dashDot" => 8, "lgDashDot" => 9, "lgDashDotDot" => 10, _ => 0,
            };
            if (dashing != 0)
            {
                options[ArtPropertyId.LineDashing] = ((uint)dashing, null);
            }
        }

        if (!Child(properties, "effectLst").IsNull && Child(properties, "effectLst").FirstChild is { IsNull: false })
        {
            notes.Add("effects dropped");
        }

        MarkupNode common = Child(nv, "cNvPr");
        bool hidden = !common.IsNull && common.GetAttribute("hidden") is "1" or "true";
        foreach ((int id, string attribute) in new[] { (ArtPropertyId.Name, "name"), (ArtPropertyId.Description, "descr") })
        {
            if (!common.IsNull && common.GetAttribute(attribute) is { Length: > 0 } value)
            {
                byte[] data = Encoding.Unicode.GetBytes((value.Length > 1000 ? value[..1000] : value) + "\0");
                options[id] = ((uint)data.Length, data);
            }
        }

        if (hidden)
        {
            options[0x03BF] = (0x00020002, null);
        }

        if (!Child(common, "hlinkClick").IsNull)
        {
            notes.Add("hyperlink of the shape dropped");
        }

        if (shape.GetAttribute("textlink") is { Length: > 0 })
        {
            notes.Add("link of the text to a cell dropped");
        }

        // [MS-ODRAW] §2.4.24 MSOSPT and ECMA-376 Part 1 ST_ShapeType.
        bool textBox = o.Kind == "text box";
        string? preset = Child(properties, "prstGeom") is { IsNull: false } geometry ? geometry.GetAttribute("prst") : null;
        int type = preset switch
        {
            "rect" => textBox ? 202 : 1, "roundRect" => 2, "ellipse" => 3, "diamond" => 4, "triangle" => 5, "rtTriangle" => 6, "parallelogram" => 7,
            "trapezoid" => 8, "hexagon" => 9, "octagon" => 10, "plus" => 11, "star5" => 12, "rightArrow" => 13, "wedgeRectCallout" => 61,
            "wedgeRoundRectCallout" => 62, "wedgeEllipseCallout" => 63, "flowChartProcess" => 109, "flowChartDecision" => 110, _ => 0,
        };
        if (type == 0)
        {
            notes.Add("shape outline written as a rectangle");
            type = 1;
        }

        int objectType = textBox ? 0x06 : type switch { 1 => 0x02, 3 => 0x03, _ => 0x1E };

        MarkupNode anchorData = Child(o.Anchor, "clientData");
        int cmo = (anchorData.IsNull || anchorData.GetAttribute("fLocksWithSheet") is not ("0" or "false") ? 0x0001 : 0)
            | (anchorData.IsNull || anchorData.GetAttribute("fPrintsWithSheet") is not ("0" or "false") ? 0x0010 : 0);
        int anchorFlags = o.Anchor.GetAttribute("editAs") switch { "oneCell" => 2, "absolute" => 3, _ => 0 };

        var text = new StringBuilder();
        var runs = new List<(int Start, int Font)>();
        string? alignment = Text(body, style, text, runs, notes);
        int flags = (alignment switch { "ctr" => 2, "r" => 3, "just" => 4, "dist" => 7, _ => 1 } << 1)
            | ((bodyProperties.IsNull ? null : bodyProperties.GetAttribute("anchor")) switch { "ctr" => 2, "b" => 3, "just" => 4, "dist" => 7, _ => 1 } << 4)
            | 0x0200; // fLockText
        int rotation = (bodyProperties.IsNull ? null : bodyProperties.GetAttribute("vert")) switch { "wordArtVert" => 1, "vert270" => 2, "vert" or "eaVert" => 3, _ => 0 };

        var optionBytes = new BiffBuffer();
        foreach ((int id, (uint value, byte[]? data)) in options)
        {
            optionBytes.U16(data is null ? id : id | 0x8000);
            optionBytes.U32(value);
        }

        foreach ((int _, (uint _, byte[]? data)) in options)
        {
            if (data is not null)
            {
                optionBytes.Bytes(data);
            }
        }

        return new BoxOut(type, objectType, cmo, anchor, anchorFlags, shapeFlags, optionBytes.Span.ToArray(), options.Count, text.ToString(), runs, flags, rotation);
    }

    // The text of the body, one line per paragraph or break, and a run wherever the font changes. Gives the alignment of the first paragraph:
    // a BIFF8 text object has one.
    private string? Text(MarkupNode body, MarkupNode style, StringBuilder text, List<(int Start, int Font)> runs, List<string> notes)
    {
        CellFont usual = _wb.Styles.FontCount > 0 ? _wb.Styles.GetFont(0) : new CellFont("Calibri", 11);
        MarkupNode fontRef = Child(style, "fontRef");
        StyleColor defaultColor = fontRef.IsNull ? default : Color(fontRef, 0, null, notes) ?? default;
        string? alignment = null;
        bool first = true;
        MarkupNode end = default;
        foreach (MarkupNode p in body.IsNull ? default : body.ChildElements)
        {
            if (p.LocalNameString != "p")
            {
                continue;
            }

            MarkupNode paragraph = Child(p, "pPr");
            string own = (paragraph.IsNull ? null : paragraph.GetAttribute("algn")) ?? "l";
            if (first)
            {
                alignment = own;
            }
            else
            {
                if (own != alignment)
                {
                    notes.Add("paragraph alignments made the same");
                }

                // The end mark of a paragraph carries the font of the line break.
                if (!end.IsNull && runs.Count > 0)
                {
                    int font = _styles.AddTextFont(Font(end, usual, defaultColor, notes));
                    if (runs[^1].Font != font)
                    {
                        runs.Add((text.Length, font));
                    }
                }

                text.Append('\n');
            }

            first = false;
            end = Child(p, "endParaRPr");
            foreach (MarkupNode r in p.ChildElements)
            {
                if (r.LocalNameString == "br")
                {
                    text.Append('\n');
                }
                else if (r.LocalNameString is "r" or "fld" && Child(r, "t") is { IsNull: false } t && t.InnerText is { Length: > 0 } value)
                {
                    int font = _styles.AddTextFont(Font(Child(r, "rPr"), usual, defaultColor, notes));
                    if (runs.Count == 0 || runs[^1].Font != font)
                    {
                        // The first run starts the text, whatever breaks stand before it.
                        runs.Add((runs.Count == 0 ? 0 : text.Length, font));
                    }

                    text.Append(value);
                }
            }
        }

        if (text.Length > 0 && runs.Count == 0)
        {
            runs.Add((0, _styles.AddTextFont(usual)));
        }

        if (text.Length > short.MaxValue)
        {
            notes.Add("text cut at 32,767 characters");
            text.Length = short.MaxValue;
        }

        runs.RemoveAll(x => x.Start >= text.Length);
        if (runs.Count > MaxTextRuns)
        {
            notes.Add("formatting runs after the first 1,000 dropped");
            runs.RemoveRange(MaxTextRuns, runs.Count - MaxTextRuns);
        }

        return alignment;
    }

    private static CellFont Font(MarkupNode run, CellFont usual, StyleColor defaultColor, List<string> notes)
    {
        if (run.IsNull)
        {
            return usual with { Color = defaultColor, Scheme = null };
        }

        double size = int.TryParse(run.GetAttribute("sz"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int sz) ? Math.Clamp(sz / 100.0, 1, 409) : usual.Size;
        string? face = Child(run, "latin") is { IsNull: false } latin && latin.GetAttribute("typeface") is { Length: > 0 } t && t[0] != '+' ? t : usual.Name;
        int baseline = int.TryParse(run.GetAttribute("baseline"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int b) ? b : 0;
        return new CellFont(
            face,
            size,
            run.GetAttribute("b") is "1" or "true",
            run.GetAttribute("i") is "1" or "true",
            run.GetAttribute("strike") is "sngStrike" or "dblStrike",
            run.GetAttribute("u") switch { null or "none" => FontUnderline.None, "dbl" => FontUnderline.Doubled, _ => FontUnderline.Straight },
            baseline > 0 ? FontVerticalAlignment.Superscript : baseline < 0 ? FontVerticalAlignment.Subscript : FontVerticalAlignment.Baseline,
            Child(run, "solidFill") is { IsNull: false } solid ? Color(solid, 0, null, notes) ?? defaultColor : defaultColor);
    }

    // The colour inside a fill or style reference (ECMA-376 Part 1 §20.1); the theme indexes are those of SpreadsheetML.
    private static StyleColor? Color(MarkupNode holder, int opacityId, SortedDictionary<int, (uint Value, byte[]? Data)>? options, List<string> notes)
    {
        foreach (MarkupNode c in holder.ChildElements)
        {
            string? value = c.GetAttribute("val");
            StyleColor? color = null;
            if (c.LocalNameString == "srgbClr" && int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int rgb))
            {
                color = StyleColor.FromRgb(rgb);
            }
            else if (c.LocalNameString == "sysClr" && int.TryParse(c.GetAttribute("lastClr"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int last))
            {
                color = StyleColor.FromRgb(last);
            }
            else if (c.LocalNameString == "schemeClr")
            {
                int index = value switch
                {
                    "lt1" or "bg1" => 0, "dk1" or "tx1" => 1, "lt2" or "bg2" => 2, "dk2" or "tx2" => 3, "accent1" => 4, "accent2" => 5,
                    "accent3" => 6, "accent4" => 7, "accent5" => 8, "accent6" => 9, "hlink" => 10, "folHlink" => 11, _ => -1,
                };
                color = index < 0 ? null : StyleColor.FromTheme(index);
            }

            if (color is null)
            {
                break;
            }

            foreach (MarkupNode m in c.ChildElements)
            {
                if (m.LocalNameString == "alpha" && options is not null && int.TryParse(m.GetAttribute("val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int alpha))
                {
                    options[opacityId] = ((uint)(Math.Clamp(alpha, 0, 100_000) * 0x10000L / 100_000), null);
                }
                else
                {
                    notes.Add("colour adjustments dropped");
                }
            }

            return color;
        }

        notes.Add("colour that could not be read dropped");
        return null;
    }

    // [MS-ODRAW] §2.2.2 OfficeArtCOLORREF: red in the low byte.
    private uint ColorValue(StyleColor color)
    {
        int rgb = _wb.Styles.ResolveColor(color) & 0xFFFFFF;
        return (uint)(((rgb >> 16) & 0xFF) | (rgb & 0xFF00) | ((rgb & 0xFF) << 16));
    }

    // Column widths and row heights as the reader of these anchors takes them.
    private static long ColumnEmu(Worksheet ws, int column)
    {
        foreach (ColumnProperties c in ws.Columns)
        {
            if (column + 1 >= c.Min && column + 1 <= c.Max)
            {
                return (c.Flags & ColumnOptions.Hidden) != 0 ? 0 : (long)((c.Width * 7) + 0.5) * 9525;
            }
        }

        MarkupNode format = Child(ws.LayoutMarkup, "sheetFormatPr");
        int chars = !format.IsNull && int.TryParse(format.GetAttribute("baseColWidth"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ? Math.Clamp(n, 0, 255) : 8;
        return (chars * 7L + 12) / 8 * 8 * 9525;
    }

    private static long RowEmu(Worksheet ws, int row)
    {
        RowProperties properties = ws.GetRow(row + 1);
        if (properties.Hidden)
        {
            return 0;
        }

        double points = properties.Height;
        if (points < 0)
        {
            MarkupNode format = Child(ws.LayoutMarkup, "sheetFormatPr");
            points = !format.IsNull && double.TryParse(format.GetAttribute("defaultRowHeight"), NumberStyles.Float, CultureInfo.InvariantCulture, out double h) ? h : 15;
        }

        return (long)(points * 12700);
    }

    // [MS-ODRAW] §2.2.14 OfficeArtSpContainer of a shape on a sheet; its length counts the text box marker of the next record.
    private static byte[] BoxShape(BoxOut box, int id)
    {
        var body = new BiffBuffer();
        Escher(body, 2, box.ShapeType, 0xF00A, 8);
        body.U32((uint)id);
        body.U32((uint)box.ShapeFlags);
        Escher(body, 3, box.OptionCount, 0xF00B, box.Options.Length);
        body.Bytes(box.Options);
        Escher(body, 0, 0, 0xF010, 18);
        body.U16(box.AnchorFlags);
        foreach (int v in box.Anchor)
        {
            body.U16(v);
        }

        Escher(body, 0, 0, 0xF011, 0);
        var container = new BiffBuffer();
        Escher(container, 0xF, 0, 0xF004, body.Length + TextBoxMarkerLength);
        container.Bytes(body.Span);
        return container.Span.ToArray();
    }

    // [MS-XLS] §2.4.181 Obj: FtCmo, then four reserved bytes.
    private void WriteShapeObject(BoxOut box, int id)
    {
        var b = new BiffBuffer();
        b.U16(0x15);
        b.U16(0x12);
        b.U16(box.ObjectType);
        b.U16(id);
        b.U16(box.CmoFlags);
        b.Zeros(12);
        b.U32(0);
        _s.Record(0x005D, b);
    }

    private void WriteShapeText(BoxOut box) =>
        WriteTextObject(box.Text, box.TextFlags, box.Rotation, [.. box.Runs.Select(r => (r.Start, _styles.TextFont(r.Font)))]);
}
