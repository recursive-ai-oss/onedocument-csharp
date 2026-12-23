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

    private const int MaxGroupDepth = 32;

    private sealed class BoxOut
    {
        public int ShapeType;
        public int ObjectType;
        public int CmoFlags;
        public int ShapeFlags;
        public byte[] Options = [];
        public int OptionCount;
        public string Text = string.Empty;
        public List<(int Start, int Font)> Runs = [];
        public int TextFlags;
        public int Rotation;

        // A shape of the sheet is anchored to cells; a member of a group has a rectangle in the group's space.
        public int[]? Anchor;
        public int AnchorFlags;
        public int[]? Child;

        // Of a group: the space of its members, and how many of the boxes after it are in it.
        public int[]? Space;
        public int Members;

        // The cell the text follows, as formula text and as BIFF8 tokens.
        public string? Link;
        public byte[]? Formula;
        public string Place = string.Empty;

        public bool IsGroup => Space is not null;
    }

    private readonly Dictionary<int, List<BoxOut>> _boxes = [];
    private readonly List<string> _lostShapes = [];
    private long _lostShapeCount;
    private readonly List<string> _changedShapes = [];
    private long _changedShapeCount;

    private List<BoxOut> Boxes(int si) => _boxes.TryGetValue(si, out List<BoxOut>? list) ? list : [];

    private void LostShape(string what)
    {
        _lostShapeCount++;
        if (_lostShapes.Count < MaxPlaces)
        {
            _lostShapes.Add(what);
        }
    }

    private void ChangedShape(string what)
    {
        _changedShapeCount++;
        if (_changedShapes.Count < MaxPlaces)
        {
            _changedShapes.Add(what);
        }
    }

    // Runs before the styles are frozen: the text brings its own fonts.
    private void CollectShapes()
    {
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

                if (o.Kind == "group")
                {
                    Group(ws, o, o.Shape, boxes, 0);
                }
                else if (!(o.Shape.IsNull is false && o.Shape.LocalNameString == "sp" && Holds(o.Shape) && Add(ws, o, o.Shape, boxes, member: false)))
                {
                    LostShape(o.Kind + " at " + o.Place);
                }
            }
        }
    }

    // After the names are encoded and before the workbook globals are written: a link to another sheet adds to the sheet table.
    private void EncodeShapeLinks()
    {
        foreach (BoxOut box in _boxes.Values.SelectMany(x => x))
        {
            if (box.Link is not { } link)
            {
                continue;
            }

            if (TryEncodeText(link, 0, 0, out Encoded? e, out _, referenceResult: true) && e!.Rgcb.Length == 0)
            {
                box.Formula = e.Rgce;
            }
            else
            {
                ChangedShape("link of the text to a cell dropped at " + box.Place);
            }
        }

        static string Join(List<string> places, long n) =>
            string.Join("; ", places) + (n > places.Count ? "; and " + (n - places.Count).ToString(CultureInfo.InvariantCulture) + " more" : string.Empty) + ".";

        if (_lostShapeCount > 0)
        {
            _loss.Report("loss.drawing-shapes", "drawing shapes", _lostShapeCount, "Not written: " + Join(_lostShapes, _lostShapeCount));
        }

        if (_changedShapeCount > 0)
        {
            _loss.Report("loss.drawing-shape-details", "shape formatting", _changedShapeCount, "Shapes written with their text, but changed: " + Join(_changedShapes, _changedShapeCount));
        }
    }

    // A text box, a shape with text, or one that shows the text of a cell.
    private static bool Holds(MarkupNode shape) =>
        Child(Child(shape, "nvSpPr"), "cNvSpPr") is { IsNull: false } c && c.GetAttribute("txBox") is "1" or "true" || shape.GetAttribute("textlink") is { Length: > 0 } || HasText(shape);

    private bool Add(Worksheet ws, DrawingObject o, MarkupNode shape, List<BoxOut> boxes, bool member)
    {
        var notes = new List<string>();
        if (boxes.Count >= MaxBoxes || Box(ws, o, shape, member, notes) is not { } box)
        {
            return false;
        }

        boxes.Add(box);
        foreach (string what in notes.Distinct())
        {
            ChangedShape(what + " at " + o.Place);
        }

        return true;
    }

    // [MS-ODRAW] §2.2.16 OfficeArtSpgrContainer: the group's own shape, then its members. A group is written when something of it is.
    private bool Group(Worksheet ws, DrawingObject o, MarkupNode group, List<BoxOut> boxes, int depth)
    {
        Nesting.Check();
        int at = boxes.Count;
        var lost = new List<string>();
        var own = new BoxOut { Place = o.Place };
        bool placed = depth < MaxGroupDepth && boxes.Count < MaxBoxes && GroupShape(ws, o, group, own, depth > 0);
        if (placed)
        {
            boxes.Add(own);
            foreach (MarkupNode member in group.ChildElements)
            {
                switch (member.LocalNameString)
                {
                    case "sp" when Holds(member) && Add(ws, o, member, boxes, member: true):
                        break;
                    case "sp" or "cxnSp" or "contentPart" or "AlternateContent":
                        lost.Add((member.LocalNameString == "cxnSp" ? "connector or line" : "shape") + " in a group at " + o.Place);
                        break;
                    case "grpSp":
                        Group(ws, o, member, boxes, depth + 1);
                        break;
                }
            }

            own.Members = boxes.Count - at - 1;
        }

        if (placed && own.Members > 0)
        {
            foreach (string what in lost)
            {
                LostShape(what);
            }

            return true;
        }

        if (boxes.Count > at)
        {
            boxes.RemoveAt(at);
        }

        // A group of pictures and charts alone is reported with those.
        if (!placed || lost.Count > 0)
        {
            LostShape("group at " + o.Place);
        }

        return false;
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

    // The cells an anchor element names, as the reader of BIFF8 takes them; false when it has no place on the grid.
    private static bool Place(Worksheet ws, DrawingObject o, BoxOut box)
    {
        MarkupNode from = Child(o.Anchor, "from");
        MarkupNode to = Child(o.Anchor, "to");
        if (from.IsNull || to.IsNull)
        {
            return false;
        }

        int col1 = Number(from, "col"), row1 = Number(from, "row"), col2 = Number(to, "col"), row2 = Number(to, "row");
        if (col1 < 0 || row1 < 0 || col2 < col1 || row2 < row1 || col2 >= MaxColumns || row2 >= MaxRows)
        {
            return false;
        }

        box.Anchor =
        [
            col1, Part(Number(from, "colOff"), ColumnEmu(ws, col1), 1024), row1, Part(Number(from, "rowOff"), RowEmu(ws, row1), 256),
            col2, Part(Number(to, "colOff"), ColumnEmu(ws, col2), 1024), row2, Part(Number(to, "rowOff"), RowEmu(ws, row2), 256),
        ];
        box.AnchorFlags = o.Anchor.GetAttribute("editAs") switch { "oneCell" => 2, "absolute" => 3, _ => 0 };
        return true;
        static int Part(int offset, long size, int parts) => size <= 0 ? 0 : (int)Math.Clamp(((offset * (long)parts) + (size / 2)) / size, 0, parts - 1);
    }

    // The place of a member of a group: the box of its transform, turned as the anchor of a shape of its angle holds it.
    private static int[]? Member(MarkupNode transform)
    {
        MarkupNode off = Child(transform, "off"), ext = Child(transform, "ext");
        if (off.IsNull || ext.IsNull || !Long(off, "x", out long x) || !Long(off, "y", out long y) || !Long(ext, "cx", out long cx) || !Long(ext, "cy", out long cy))
        {
            return null;
        }

        double degrees = Turn(transform) / 60000.0 % 360;
        degrees = degrees < 0 ? degrees + 360 : degrees;
        if (degrees is >= 45 and < 135 or >= 225 and < 315)
        {
            x += (cx - cy) / 2;
            y += (cy - cx) / 2;
            (cx, cy) = (cy, cx);
        }

        return [Narrow(x), Narrow(y), Narrow(x + cx), Narrow(y + cy)];
    }

    // Coordinates are bounded so that sums of them cannot overflow.
    private static bool Long(MarkupNode node, string attribute, out long value)
    {
        bool read = long.TryParse(node.GetAttribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        value = Math.Clamp(value, int.MinValue, int.MaxValue);
        return read;
    }

    private static int Narrow(long value) => (int)Math.Clamp(value, int.MinValue, int.MaxValue);

    private static int Turn(MarkupNode transform) =>
        !transform.IsNull && int.TryParse(transform.GetAttribute("rot"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int rot) ? rot : 0;

    // The rotation, flips, name and visibility that shapes and groups share.
    private static int Common(MarkupNode transform, MarkupNode common, SortedDictionary<int, (uint Value, byte[]? Data)> options)
    {
        if (Turn(transform) is var rot && rot != 0)
        {
            options[ArtPropertyId.Rotation] = ((uint)(int)(rot / 60000.0 * 65536), null);
        }

        int shapeFlags = 0;
        if (!transform.IsNull && transform.GetAttribute("flipH") is "1" or "true")
        {
            shapeFlags |= (int)ArtShapeAttributes.FlipH;
        }

        if (!transform.IsNull && transform.GetAttribute("flipV") is "1" or "true")
        {
            shapeFlags |= (int)ArtShapeAttributes.FlipV;
        }

        foreach ((int id, string attribute) in new[] { (ArtPropertyId.Name, "name"), (ArtPropertyId.Description, "descr") })
        {
            if (!common.IsNull && common.GetAttribute(attribute) is { Length: > 0 } value)
            {
                byte[] data = Encoding.Unicode.GetBytes((value.Length > 1000 ? value[..1000] : value) + "\0");
                options[id] = ((uint)data.Length, data);
            }
        }

        if (!common.IsNull && common.GetAttribute("hidden") is "1" or "true")
        {
            options[0x03BF] = (0x00020002, null);
        }

        return shapeFlags;
    }

    // [MS-XLS] §2.5.143 FtCmo: fLocked and fPrint.
    private static int ObjectFlags(MarkupNode anchor)
    {
        MarkupNode data = Child(anchor, "clientData");
        return (data.IsNull || data.GetAttribute("fLocksWithSheet") is not ("0" or "false") ? 0x0001 : 0)
            | (data.IsNull || data.GetAttribute("fPrintsWithSheet") is not ("0" or "false") ? 0x0010 : 0);
    }

    private static void Encode(SortedDictionary<int, (uint Value, byte[]? Data)> options, BoxOut box)
    {
        var bytes = new BiffBuffer();
        foreach ((int id, (uint value, byte[]? data)) in options)
        {
            bytes.U16(data is null ? id : id | 0x8000);
            bytes.U32(value);
        }

        foreach ((int _, (uint _, byte[]? data)) in options)
        {
            if (data is not null)
            {
                bytes.Bytes(data);
            }
        }

        box.Options = bytes.Span.ToArray();
        box.OptionCount = options.Count;
    }

    private static bool GroupShape(Worksheet ws, DrawingObject o, MarkupNode group, BoxOut box, bool member)
    {
        MarkupNode transform = Child(Child(group, "grpSpPr"), "xfrm");
        MarkupNode off = Child(transform, "chOff"), ext = Child(transform, "chExt");
        if (off.IsNull || ext.IsNull || !Long(off, "x", out long x) || !Long(off, "y", out long y) || !Long(ext, "cx", out long cx) || !Long(ext, "cy", out long cy))
        {
            return false;
        }

        if (member ? (box.Child = Member(transform)) is null : !Place(ws, o, box))
        {
            return false;
        }

        var options = new SortedDictionary<int, (uint Value, byte[]? Data)>();
        box.ShapeFlags = Common(transform, Child(Child(group, "nvGrpSpPr"), "cNvPr"), options) | 0x00000201 | (member ? 0x2 : 0); // fGroup, fHaveAnchor, fChild
        box.Space = [Narrow(x), Narrow(y), Narrow(x + cx), Narrow(y + cy)];
        box.CmoFlags = ObjectFlags(o.Anchor);
        Encode(options, box);
        return true;
    }

    // Null when the shape has no place.
    private BoxOut? Box(Worksheet ws, DrawingObject o, MarkupNode shape, bool member, List<string> notes)
    {
        var box = new BoxOut { Place = o.Place };
        MarkupNode nv = Child(shape, "nvSpPr");
        MarkupNode properties = Child(shape, "spPr");
        MarkupNode style = Child(shape, "style");
        MarkupNode body = Child(shape, "txBody");
        MarkupNode bodyProperties = Child(body, "bodyPr");
        MarkupNode transform = Child(properties, "xfrm");
        if (member ? (box.Child = Member(transform)) is null : !Place(ws, o, box))
        {
            return null;
        }

        var options = new SortedDictionary<int, (uint Value, byte[]? Data)>();

        MarkupNode common = Child(nv, "cNvPr");
        // fHaveAnchor, fHaveSpt, fChild ([MS-ODRAW] §2.2.40)
        int shapeFlags = Common(transform, common, options) | 0x00000A00 | (member ? 0x2 : 0);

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

        if (!Child(common, "hlinkClick").IsNull)
        {
            notes.Add("hyperlink of the shape dropped");
        }

        if (shape.GetAttribute("textlink") is { Length: > 0 } link)
        {
            box.Link = link;
        }

        if (shape.GetAttribute("macro") is { Length: > 0 } macro)
        {
            notes.Add("macro " + macro + " of the shape dropped");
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

        var text = new StringBuilder();
        var runs = new List<(int Start, int Font)>();
        string? alignment = Text(body, style, text, runs, notes);
        int flags = (alignment switch { "ctr" => 2, "r" => 3, "just" => 4, "dist" => 7, _ => 1 } << 1)
            | ((bodyProperties.IsNull ? null : bodyProperties.GetAttribute("anchor")) switch { "ctr" => 2, "b" => 3, "just" => 4, "dist" => 7, _ => 1 } << 4)
            | 0x0200; // fLockText
        int rotation = (bodyProperties.IsNull ? null : bodyProperties.GetAttribute("vert")) switch { "wordArtVert" => 1, "vert270" => 2, "vert" or "eaVert" => 3, _ => 0 };

        box.ShapeType = type;
        box.ObjectType = objectType;
        box.CmoFlags = ObjectFlags(o.Anchor);
        box.ShapeFlags = shapeFlags;
        box.Text = text.ToString();
        box.Runs = runs;
        box.TextFlags = flags;
        box.Rotation = rotation;
        Encode(options, box);
        return box;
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

    // [MS-ODRAW] §2.2.14 OfficeArtSpContainer of a shape or group on a sheet; its length counts the text box marker of the next record.
    private static byte[] BoxShape(BoxOut box, int id)
    {
        var body = new BiffBuffer();
        if (box.Space is { } space)
        {
            Escher(body, 1, 0, 0xF009, 16);
            foreach (int v in space)
            {
                body.U32((uint)v);
            }
        }

        Escher(body, 2, box.ShapeType, 0xF00A, 8);
        body.U32((uint)id);
        body.U32((uint)box.ShapeFlags);
        Escher(body, 3, box.OptionCount, 0xF00B, box.Options.Length);
        body.Bytes(box.Options);
        if (box.Child is { } child)
        {
            Escher(body, 0, 0, 0xF00F, 16);
            foreach (int v in child)
            {
                body.U32((uint)v);
            }
        }
        else
        {
            Escher(body, 0, 0, 0xF010, 18);
            body.U16(box.AnchorFlags);
            foreach (int v in box.Anchor!)
            {
                body.U16(v);
            }
        }

        Escher(body, 0, 0, 0xF011, 0);
        var container = new BiffBuffer();
        Escher(container, 0xF, 0, 0xF004, body.Length + (box.IsGroup ? 0 : TextBoxMarkerLength));
        container.Bytes(body.Span);
        return container.Span.ToArray();
    }

    // The pieces of the drawing, one per shape. The first shape of a group is preceded by the header of the group's container, whose
    // length counts everything in it.
    private static List<byte[]> BoxShapes(List<BoxOut> boxes, int baseId)
    {
        var pieces = new byte[boxes.Count][];
        var sizes = new int[boxes.Count];
        for (int k = boxes.Count - 1; k >= 0; k--)
        {
            BoxOut box = boxes[k];
            byte[] shape = BoxShape(box, baseId + 1 + k);
            if (!box.IsGroup)
            {
                pieces[k] = shape;
                sizes[k] = shape.Length + TextBoxMarkerLength;
                continue;
            }

            int length = shape.Length;
            for (int m = k + 1; m <= k + box.Members; m += boxes[m].Members + 1)
            {
                length += sizes[m];
            }

            var header = new BiffBuffer();
            Escher(header, 0xF, 0, 0xF003, length);
            header.Bytes(shape);
            pieces[k] = header.Span.ToArray();
            sizes[k] = length + 8;
        }

        return [.. pieces];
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
        if (box.IsGroup)
        {
            b.U16(0x06); // FtGmo
            b.U16(2);
            b.U16(0);
        }

        b.U32(0);
        _s.Record(0x005D, b);
    }

    private void WriteShapeText(BoxOut box) =>
        WriteTextObject(box.Text, box.TextFlags, box.Rotation, [.. box.Runs.Select(r => (r.Start, _styles.TextFont(r.Font)))], box.Formula);
}
