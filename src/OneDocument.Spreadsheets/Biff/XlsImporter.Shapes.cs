using System.Buffers.Binary;
using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.OfficeArt;

namespace RecursiveAI.OneDocument.Spreadsheets.Biff;

// Text boxes and other drawn shapes that hold text become DrawingML shapes (ECMA-376 Part 1 §20.5). Every drawn object of a sheet
// is either written or named, with its sheet and anchor cell, in the loss report.
internal sealed partial class XlsImporter
{
    private const int FtCmoHidden = 0x0002;

    /// <summary>The text of a TxO record: its characters, the formatting runs (first character, font), alignment and orientation.</summary>
    private sealed record TextInfo(string Text, List<(int Start, int Font)> Runs, int Flags, int Rotation, bool Linked, string? Link);

    /// <summary>One shape of a sheet's drawing, as far as the conversion needs it.</summary>
    private sealed class SheetShape
    {
        public int Offset;
        public int Type;
        public int Flags;
        public int[]? Anchor;
        public int AnchorFlags;
        public int ClientDataEnd = -1;
        public int Object = -1;
        public List<SheetShape>? Members;

        /// <summary>Of a group: the coordinate space its members are placed in (OfficeArtFSPGR).</summary>
        public int[]? Space;

        /// <summary>Of a member of a group: its place in the group's space (OfficeArtChildAnchor).</summary>
        public int[]? Child;
        public readonly ArtProperties Properties = new();
    }

    // Losses that name their place: one report per code at the end, whatever the number of sheets.
    private readonly Dictionary<string, (string Feature, string Lead, long Count, List<string> Places)> _placedLosses = new(StringComparer.Ordinal);

    private const int MaxPlaces = 20;

    // The top-level shapes of the sheet by their offset, for the name and macro of its pictures.
    private readonly Dictionary<int, SheetShape> _pictureShapes = [];

    private const int CellColumns = 256;

    private void LoseAt(string code, string feature, string lead, string what, int[]? anchor, long count = 1)
    {
        if (!_placedLosses.TryGetValue(code, out var entry))
        {
            entry = (feature, lead, 0, []);
        }

        if (entry.Places.Count < MaxPlaces)
        {
            string sheet = _sheet!.Sheet.Name;
            if (sheet.Any(c => !char.IsLetterOrDigit(c) && c != '_'))
            {
                sheet = "'" + sheet.Replace("'", "''", StringComparison.Ordinal) + "'";
            }

            string where = anchor is { } a && a[0] < CellAddress.MaxColumns && a[2] < CellAddress.MaxRows
                ? sheet + "!" + new CellAddress(a[2] + 1, a[0] + 1).ToString()
                : sheet + " (no anchor)";
            entry.Places.Add(what + " at " + where);
        }

        _placedLosses[code] = entry with { Count = entry.Count + count };
    }

    private void ReportPlacedLosses()
    {
        foreach ((string code, var e) in _placedLosses)
        {
            long more = e.Count - e.Places.Count;
            Lose(code, e.Feature, e.Count, e.Lead + ": " + string.Join("; ", e.Places) + (more > 0 ? "; and " + more.ToString(CultureInfo.InvariantCulture) + " more" : string.Empty) + ".");
        }
    }

    /// <summary>A shape to write, with the offset that orders it among the pictures; a group holds what is written of its members.</summary>
    private sealed record Planned(int Offset, SheetShape Shape, TextInfo? Text, List<Planned>? Members);

    private void LoseShape(string what, int[]? anchor) => LoseAt("loss.drawing-shapes", "drawing shapes", "Not carried into the workbook", what, anchor);

    private void LoseControl(string what, int[]? anchor) => LoseAt("loss.form-controls", "form controls", "Not carried into the workbook", what, anchor);

    private void Approximate(string what, int[]? anchor) => LoseAt("loss.drawing-shape-details", "shape formatting", "Shapes carried with their text, but changed", what, anchor);

    // ---- TxO ----

    // [MS-XLS] §2.4.329 TxO: the text and then its formatting runs (§2.5.272 TxORuns) are in the CONTINUE records after it; the text is led by
    // a flag byte.
    private void TextObject(BiffRecord r, ref int i)
    {
        SheetFeatureData f = _sheetFeatures;
        // Only the CONTINUE records that hold the text and its runs are the text object's: Excel continues the drawing in the ones after them.
        int parts = TextParts(i, r.Length < 14 ? 0 : U16(r, 10), r.Length < 14 ? 0 : U16(r, 12));
        RecordReader rd = RecordReader.Open(_rs, i, parts > 0, out int last, parts);
        i = last;
        if (r.Length < 14)
        {
            DamagedText(r, "The TxO record is shorter than its fixed fields.");
            return;
        }

        int cch = U16(r, 10);
        int cbRuns = U16(r, 12);
        var runs = new List<(int, int)>();
        string text = string.Empty;
        if (cch > 0)
        {
            // Skip what is left of the TxO record itself: the text starts with the first CONTINUE.
            rd.Skip(rd.RemainingInPart);
            if (rd.Remaining <= 0)
            {
                DamagedText(r, "The TxO record counts " + I(cch) + " characters but no CONTINUE record follows it.");
                return;
            }

            byte flag = rd.U8();
            text = rd.Chars(cch, (flag & 1) != 0, Encoding.Latin1);
            if (rd.Overrun || text.Length < cch)
            {
                DamagedText(r, "The text of the TxO record ends after " + I(text.Length) + " of " + I(cch) + " characters.");
            }
            else if (rd.Remaining < cbRuns)
            {
                DamagedText(r, "The formatting runs of the TxO record are cut off.");
            }

            int previous = -1;
            for (int k = 0; k < cbRuns / 8 && rd.Remaining >= 8; k++)
            {
                int start = rd.U16();
                int font = rd.U16();
                rd.Skip(4);
                if (start >= cch)
                {
                    break; // the closing run (§2.5.271 TxOLastRun)
                }

                if (start <= previous)
                {
                    DamagedText(r, "The formatting runs of the TxO record are not in order.");
                    break;
                }

                previous = start;
                runs.Add((start, font));
            }
        }

        // [MS-XLS] §2.4.329 TxO fmla, an ObjFmla: its size, the size of the tokens, four unused bytes and the tokens.
        bool linked = r.Length >= 18 && U16(r, 16) != 0;
        string? link = null;
        int cce = linked && r.Length >= 24 ? U16(r, 18) & 0x7FFF : 0;
        if (_version >= 8 && cce > 0 && 24 + cce <= r.Length && _rs.Data(r).Span[24] is 0x23 or 0x24 or 0x25 or 0x3A or 0x3B or 0x43 or 0x44 or 0x45 or 0x5A or 0x5B)
        {
            link = DecodeToText(_rs.Data(r).Slice(24, cce), default, 0, 0, r.Offset);
        }

        var info = new TextInfo(text, runs, U16(r, 0), U16(r, 2), linked, link);
        int owner = f.Objects.Count - 1;
        if (owner < 0 || f.Texts.ContainsKey(owner))
        {
            if (text.Length > 0)
            {
                LoseShape("text without a drawn object", null);
            }

            return;
        }

        f.Texts[owner] = info;
        if (f.LastObjectType == 0x19 && f.LastObjectId >= 0 && text.Length > 0)
        {
            f.ObjectTexts[f.LastObjectId] = text;
        }
    }

    // How many CONTINUE records after a TxO hold its characters (each led by a flag byte) and its formatting runs.
    private int TextParts(int index, int characters, int runBytes)
    {
        if (characters == 0)
        {
            return 0;
        }

        IReadOnlyList<BiffRecord> recs = _rs.Records;
        int k = index + 1;
        for (int read = 0; read < characters && k < recs.Count && recs[k].Type == 0x003C; k++)
        {
            int width = recs[k].Length > 0 && (U8(recs[k], 0) & 1) != 0 ? 2 : 1;
            read += Math.Max(0, recs[k].Length - 1) / width;
        }

        for (int read = 0; read < runBytes && k < recs.Count && recs[k].Type == 0x003C; k++)
        {
            read += recs[k].Length;
        }

        return k - index - 1;
    }

    // [MS-XLS] §2.1.7.20.5: the drawing of a sheet is spread over MsoDrawing records among its Obj and TxO records. Once it has grown past
    // the size of one record, Excel writes the further pieces as CONTINUE records (observed).
    private void ContinuedDrawing(BiffRecord r, ref int i)
    {
        // A piece of the drawing starts with an OfficeArt record header, whose type is 0xF000 or above; anything else continues another record.
        if (_version < 8 || !_sheetFeatures.DrawingOpen || r.Length < 8 || U16(r, 2) < 0xF000)
        {
            return;
        }

        RecordReader rd = RecordReader.Open(_rs, i, withContinues: true, out int last);
        i = last;
        AddDrawing(rd.RestJoined());
    }

    private void AddDrawing(byte[] piece)
    {
        _sheetFeatures.Drawing.Add(piece);
        _sheetFeatures.DrawingLength += piece.Length;
    }

    // What the drawing says it holds ([MS-ODRAW] OfficeArtFDG csp: the shapes of the drawing, the patriarch included) against what was read.
    private void CheckShapeCount(byte[] drawing, List<SheetShape> shapes)
    {
        long declared = 0;
        foreach (EscherRecord top in EscherReader.Children(drawing, 0, drawing.Length))
        {
            foreach (EscherRecord c in EscherReader.Children(drawing, top.DataOffset, top.End))
            {
                if (c.Type == ArtRecordType.Fdg && c.Length >= 4)
                {
                    declared += BinaryPrimitives.ReadUInt32LittleEndian(drawing.AsSpan(c.DataOffset));
                }
            }
        }

        long read = Flatten(shapes).LongCount();
        if (read < declared)
        {
            string message = "The drawing of the sheet counts " + L(declared) + " shapes and " + L(read) + " were found.";
            Defect("biff.drawing-shapes-missing", DefectSeverity.Dropped, message, _currentOffset);
            LoseAt("loss.drawing-shapes", "drawing shapes", "Not carried into the workbook", L(declared - read) + " shape(s) of the drawing that could not be found", null, declared - read);
        }
    }

    private void DamagedText(BiffRecord r, string message) => Defect("biff.text-object-damaged", DefectSeverity.Repaired, message + " The text is kept as far as it can be read.", r.Offset);

    // ---- the drawing ----

    // Reads the shapes of the drawing stream in order; a group keeps its members, which are only counted.
    private List<SheetShape> ReadShapes(byte[] d)
    {
        var shapes = new List<SheetShape>();
        var context = new ArtReadContext(_context.Limits, _context.Defects, _path);
        Walk(d, 0, d.Length, shapes, 0, context);
        return shapes;
    }

    private void Walk(byte[] d, int start, int end, List<SheetShape> into, int depth, ArtReadContext context)
    {
        OfficeLimitException.ThrowIfExceeded(nameof(OfficeLimits.MaxRecursionDepth), _context.Limits.MaxRecursionDepth, depth, DefectLocation.InRecord(_path, _currentOffset));
        foreach (EscherRecord r in EscherReader.Children(d, start, end))
        {
            if (r.Type == EscherReader.SpContainer)
            {
                into.Add(ReadShape(d, r, context));
            }
            else if (r.Type == EscherReader.SpgrContainer)
            {
                // [MS-ODRAW] §2.2.16: the first shape of a group container is the group itself; the patriarch's shapes are the top level.
                // Excel does not always count the later shapes into the containers around them, so a group is known by its own flags.
                var members = new List<SheetShape>();
                Walk(d, r.DataOffset, r.End, members, depth + 1, context);
                if (members.Count == 0)
                {
                    continue;
                }

                if ((members[0].Flags & (int)ArtShapeAttributes.Patriarch) != 0)
                {
                    into.AddRange(members);
                }
                else
                {
                    SheetShape group = members[0];
                    group.Members = members[1..];
                    into.Add(group);
                }
            }
            else if (r.IsContainer)
            {
                Walk(d, r.DataOffset, r.End, into, depth + 1, context);
            }
        }
    }

    // A group and everything in it, in the order of the drawing.
    private static IEnumerable<SheetShape> Flatten(IEnumerable<SheetShape> shapes)
    {
        foreach (SheetShape s in shapes)
        {
            yield return s;
            foreach (SheetShape m in Flatten(s.Members ?? []))
            {
                yield return m;
            }
        }
    }

    private static SheetShape ReadShape(byte[] d, EscherRecord r, ArtReadContext context)
    {
        var shape = new SheetShape { Offset = r.Offset };
        foreach (EscherRecord c in EscherReader.Children(d, r.DataOffset, r.End))
        {
            switch (c.Type)
            {
                case ArtRecordType.Fspgr when c.Length >= 16:
                    shape.Space = Rectangle(d, c.DataOffset);
                    break;
                case ArtRecordType.ChildAnchor when c.Length >= 16:
                    shape.Child = Rectangle(d, c.DataOffset);
                    break;
                case ArtRecordType.Fsp when c.Length >= 8:
                    shape.Type = c.Instance;
                    shape.Flags = BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(c.DataOffset + 4));
                    break;
                case ArtRecordType.Fopt or ArtRecordType.SecondaryFopt or ArtRecordType.TertiaryFopt:
                    shape.Properties.AddTable(ArtRecords.Parse(d.AsMemory(c.Offset, c.End - c.Offset), c.Offset, context)[0], context);
                    break;
                case ArtRecordType.ClientData:
                    shape.ClientDataEnd = c.End;
                    break;
                case ArtRecordType.ClientAnchor when c.Length >= 18:
                    int a = c.DataOffset;
                    int V(int i) => BinaryPrimitives.ReadUInt16LittleEndian(d.AsSpan(a + (i * 2)));
                    shape.AnchorFlags = V(0);
                    shape.Anchor = [Math.Min(V(1), 255), V(2), V(3), V(4), Math.Min(V(5), 255), V(6), V(7), V(8)];
                    break;
            }
        }

        return shape;
    }

    private static int[] Rectangle(byte[] d, int at) =>
    [
        BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(at)), BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(at + 4)),
        BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(at + 8)), BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(at + 12)),
    ];

    // The shapes with client data and the Obj records are in the same order ([MS-XLS] §2.4.181). When the counts differ, a shape takes the
    // Obj record that was read right after its client data.
    private void MatchObjects(List<SheetShape> shapes)
    {
        List<SheetShape> clients = [.. Flatten(shapes).Where(s => s.ClientDataEnd >= 0).OrderBy(s => s.ClientDataEnd)];
        List<ObjInfo> objects = _sheetFeatures.Objects;
        if (clients.Count == objects.Count)
        {
            for (int i = 0; i < clients.Count; i++)
            {
                clients[i].Object = i;
            }

            return;
        }

        int k = 0;
        foreach (SheetShape s in clients)
        {
            while (k < objects.Count && objects[k].DrawingAt < s.ClientDataEnd)
            {
                k++;
            }

            if (k < objects.Count && objects[k].DrawingAt == s.ClientDataEnd)
            {
                s.Object = k++;
            }
        }
    }

    /// <summary>
    /// Decides what becomes of each drawn object of the sheet: the shapes to write (in z-order, with the offset that orders them among the
    /// pictures) and a loss entry for every other one.
    /// </summary>
    private List<Planned> PlanShapes(byte[] stream)
    {
        SheetFeatureData f = _sheetFeatures;
        var write = new List<Planned>();
        var done = new HashSet<int>();
        if (_version < 8)
        {
            // Older object records have another layout, which is not read; all but those of the notes are lost.
            int lost = f.Objects.Count - f.Notes.Count(n => n.Row != 0xFFFF);
            if (lost > 0)
            {
                LoseAt("loss.drawing-shapes", "drawing shapes", "Not carried into the workbook", I(lost) + " drawn object(s) of a sheet older than Excel 97", null, lost);
            }

            return write;
        }

        List<SheetShape> shapes = stream.Length == 0 ? [] : ReadShapes(stream);
        _pictureShapes.Clear();
        foreach (SheetShape s in shapes)
        {
            _pictureShapes[s.Offset] = s;
        }

        CheckShapeCount(stream, shapes);
        MatchObjects(shapes);
        foreach (SheetShape shape in shapes)
        {
            if (shape.Members is null)
            {
                PlanShape(shape, shape.Anchor, inGroup: false, write, done);
            }
            else
            {
                PlanGroup(shape, shape.Anchor, inGroup: false, write, done);
            }
        }

        for (int k = 0; k < f.Objects.Count; k++)
        {
            ObjInfo o = f.Objects[k];
            if (done.Contains(k) || o.Type is 0x19 or 0x08 || IsArrow(o))
            {
                continue;
            }

            string what = ObjectName(o.Type) + (f.Texts.TryGetValue(k, out TextInfo? t) && t.Text.Length > 0 ? " with text" : string.Empty) + " without a shape";
            if (IsControl(o.Type))
            {
                LoseControl(what, null);
            }
            else
            {
                LoseShape(what, null);
            }
        }

        return write;
    }

    // A drop-down the application adds by itself for a filter or a validation list (FtCmo fUIObj) is not an object of the sheet.
    private static bool IsArrow(ObjInfo o) => o.Type == 0x14 && (o.Flags & 0x0100) != 0;

    private static bool IsControl(int type) => type is 0x07 or (>= 0x0B and <= 0x14);

    // A group is written when something of it is; what is not is named one by one.
    private void PlanGroup(SheetShape group, int[]? place, bool inGroup, List<Planned> write, HashSet<int> done)
    {
        if (group.Object >= 0)
        {
            done.Add(group.Object);
        }

        if ((group.Flags & (int)ArtShapeAttributes.Deleted) != 0)
        {
            return;
        }

        var members = new List<Planned>();
        bool placed = group.Object >= 0 && (inGroup ? group.Child : group.Anchor) is not null;
        if (placed)
        {
            foreach (SheetShape m in group.Members!)
            {
                if (m.Members is null)
                {
                    PlanShape(m, place, inGroup: true, members, done);
                }
                else
                {
                    PlanGroup(m, place, inGroup: true, members, done);
                }
            }
        }

        if (members.Count > 0)
        {
            write.Add(new Planned(group.Offset, group, null, members));
            return;
        }

        List<SheetShape> all = [.. Flatten(group.Members!)];
        int texts = 0;
        foreach (SheetShape m in all)
        {
            if (m.Object >= 0)
            {
                done.Add(m.Object);
                texts += _sheetFeatures.Texts.TryGetValue(m.Object, out TextInfo? t) && t.Text.Length > 0 ? 1 : 0;
            }
        }

        // A group that could be placed has had its members named already.
        if (!placed || all.Count == 0)
        {
            LoseShape("group" + Called(group) + " of " + I(all.Count) + " shapes (" + I(texts) + " with text)", place);
        }
    }

    private void PlanShape(SheetShape shape, int[]? place, bool inGroup, List<Planned> write, HashSet<int> done)
    {
        SheetFeatureData f = _sheetFeatures;
        int obj = shape.Object;
        if ((shape.Flags & (int)(ArtShapeAttributes.Deleted | ArtShapeAttributes.Patriarch | ArtShapeAttributes.Background)) != 0)
        {
            return;
        }

        string within = inGroup ? " in a group" : string.Empty;
        if (obj < 0)
        {
            LoseShape("shape" + Called(shape) + " without an object record" + within, place); // an object record left without a shape is reported below
            return;
        }

        done.Add(obj);
        if (f.OleTaken.Contains(obj))
        {
            return; // written as an embedded object
        }

        ObjInfo o = f.Objects[obj];
        f.Texts.TryGetValue(obj, out TextInfo? text);
        bool hasText = text is { Text.Length: > 0 } or { Link: not null };
        bool positioned = inGroup ? shape.Child is not null : shape.Anchor is not null;
        if (o.Type == 0x19 || IsArrow(o))
        {
            return; // notes and drop-down arrows are handled with the notes, filters and validations
        }

        if (o.Type == 0x08 && shape.Properties.GetInt(ArtPropertyId.Pib) > 0)
        {
            // A picture that stands by itself is written with the pictures; one in a group, with its group.
            if (inGroup && positioned)
            {
                write.Add(new Planned(shape.Offset, shape, null, null));
            }

            if (hasText)
            {
                LoseShape("text on a picture" + Called(shape) + within, place);
            }
        }
        else if (IsControl(o.Type))
        {
            LoseControl(ObjectName(o.Type) + Called(shape) + within, place);
        }
        else if (o.Type != 0x05 && positioned && (o.Type == 0x06 || hasText))
        {
            write.Add(new Planned(shape.Offset, shape, text, null));
        }
        else
        {
            // Shape types 136 to 175 are WordArt, whose text is a property of the shape.
            string what = shape.Type is >= 136 and <= 175 ? "WordArt" : shape.Type is 20 or (>= 32 and <= 40) ? "line or connector" : ObjectName(o.Type);
            LoseShape(what + Called(shape) + within, place);
        }
    }

    // The name the file gives a shape, for a loss entry.
    private static string Called(SheetShape shape) =>
        shape.Properties.GetString(ArtPropertyId.Name) is { Length: > 0 } name ? " \"" + (name.Length > 40 ? name[..40] + "…" : name) + "\"" : string.Empty;

    // The macro an object runs cannot be carried into a workbook without macros.
    private void LoseMacro(SheetShape shape)
    {
        if (shape.Object >= 0 && _sheetFeatures.Objects[shape.Object].Macro is { } macro)
        {
            string name = macro >= 1 && macro <= _names.Count ? " " + _names[macro - 1].Name : string.Empty;
            Approximate("macro" + name + " of" + (Called(shape) is { Length: > 0 } called ? called : " the object") + " dropped", shape.Anchor);
        }
    }

    private static string ObjectName(int type) => type switch
    {
        0x00 => "group",
        0x01 => "line",
        0x02 => "rectangle",
        0x03 => "oval",
        0x04 => "arc",
        0x05 => "chart",
        0x06 => "text box",
        0x07 => "button",
        0x08 => "picture or embedded object",
        0x09 => "polygon",
        0x0B => "check box",
        0x0C => "option button",
        0x0D => "edit box",
        0x0E => "label",
        0x0F => "dialog frame",
        0x10 => "spin button",
        0x11 => "scroll bar",
        0x12 => "list box",
        0x13 => "group box",
        0x14 => "drop-down list",
        0x1E => "shape",
        _ => "control",
    };

    // ---- writing ----

    // Writes a top-level shape or group in its anchor; <paramref name="picture"/> embeds a picture of a group and gives its relationship.
    private void AppendAnchored(StringBuilder xml, ref int id, Planned planned, Func<int, string?> picture)
    {
        SheetShape shape = planned.Shape;
        int[] a = shape.Anchor!;
        long left = ColumnStart(a[0]) + (ColumnWidth(a[0]) * Math.Clamp((int)(short)a[1], 0, 1024) / 1024);
        long top = RowStart(a[2]) + (RowEmu(a[2]) * Math.Clamp((int)(short)a[3], 0, 256) / 256);
        long width = Math.Max(0, ColumnStart(a[4]) + (ColumnWidth(a[4]) * Math.Clamp((int)(short)a[5], 0, 1024) / 1024) - left);
        long height = Math.Max(0, RowStart(a[6]) + (RowEmu(a[6]) * Math.Clamp((int)(short)a[7], 0, 256) / 256) - top);
        int cmo = _sheetFeatures.Objects[shape.Object].Flags;
        xml.Append("<xdr:twoCellAnchor editAs=\"").Append((shape.AnchorFlags & 3) switch { 0 => "twoCell", 2 => "oneCell", _ => "absolute" }).Append("\">");
        AppendMarker(xml, "from", a[0], ColumnWidth(a[0]) * Math.Clamp((int)(short)a[1], 0, 1024) / 1024, a[2], RowEmu(a[2]) * Math.Clamp((int)(short)a[3], 0, 256) / 256);
        AppendMarker(xml, "to", a[4], ColumnWidth(a[4]) * Math.Clamp((int)(short)a[5], 0, 1024) / 1024, a[6], RowEmu(a[6]) * Math.Clamp((int)(short)a[7], 0, 256) / 256);
        AppendObject(xml, ref id, planned, left, top, width, height, picture);
        xml.Append("<xdr:clientData");
        if ((cmo & 0x0001) == 0)
        {
            xml.Append(" fLocksWithSheet=\"0\"");
        }

        if ((cmo & 0x0010) == 0)
        {
            xml.Append(" fPrintsWithSheet=\"0\"");
        }

        xml.Append("/></xdr:twoCellAnchor>");
    }

    private static double Degrees(SheetShape shape)
    {
        double degrees = shape.Properties.GetInt(ArtPropertyId.Rotation) / 65536.0 % 360;
        return degrees < 0 ? degrees + 360 : degrees;
    }

    // The box a shape, picture or group is stored in (in the sheet's units, or its group's), and the transform that goes with it.
    private static void AppendTransform(StringBuilder xml, string element, SheetShape shape, long left, long top, long width, long height, bool fromSheet)
    {
        double degrees = Degrees(shape);
        long x = left, y = top, cx = width, cy = height;
        if (degrees is >= 45 and < 135 or >= 225 and < 315)
        {
            // The anchor holds the turned box; the transform holds the box before it is turned, about the same centre.
            (cx, cy) = (height, width);
            x = left + ((width - cx) / 2);
            y = top + ((height - cy) / 2);
        }

        xml.Append('<').Append(element);
        if (degrees != 0)
        {
            xml.Append(" rot=\"").Append(L((long)Math.Round(degrees * 60000) % 21_600_000)).Append('"');
        }

        if ((shape.Flags & (int)ArtShapeAttributes.FlipH) != 0)
        {
            xml.Append(" flipH=\"1\"");
        }

        if ((shape.Flags & (int)ArtShapeAttributes.FlipV) != 0)
        {
            xml.Append(" flipV=\"1\"");
        }

        xml.Append("><a:off x=\"").Append(L(fromSheet ? Math.Max(0, x) : x)).Append("\" y=\"").Append(L(fromSheet ? Math.Max(0, y) : y))
            .Append("\"/><a:ext cx=\"").Append(L(cx)).Append("\" cy=\"").Append(L(cy)).Append("\"/>");
    }

    private static void AppendName(StringBuilder xml, int id, SheetShape shape, string fallback)
    {
        ArtProperties p = shape.Properties;
        xml.Append("<xdr:cNvPr id=\"").Append(I(id)).Append("\" name=\"")
            .Append(Attribute(p.GetString(ArtPropertyId.Name) is { Length: > 0 } name ? name : fallback)).Append('"');
        if (p.GetString(ArtPropertyId.Description) is { Length: > 0 } description)
        {
            xml.Append(" descr=\"").Append(Attribute(description)).Append('"');
        }

        if (p.GetFlag(0x03BF, FtCmoHidden, false))
        {
            xml.Append(" hidden=\"1\"");
        }

        xml.Append("/>");
    }

    private void AppendObject(StringBuilder xml, ref int id, Planned planned, long left, long top, long width, long height, Func<int, string?> picture)
    {
        SheetShape shape = planned.Shape;
        ArtProperties p = shape.Properties;
        bool fromSheet = shape.Child is null;
        LoseMacro(shape);
        if (planned.Members is { } members)
        {
            xml.Append("<xdr:grpSp><xdr:nvGrpSpPr>");
            int number = ++id;
            AppendName(xml, number, shape, "Group " + I(number - 1));
            xml.Append("<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>");
            AppendTransform(xml, "a:xfrm", shape, left, top, width, height, fromSheet);

            // [MS-ODRAW] §2.2.38 OfficeArtFSPGR: the space the members' anchors are given in.
            int[] space = shape.Space ?? [Narrow(left), Narrow(top), Narrow(left + width), Narrow(top + height)];
            xml.Append("<a:chOff x=\"").Append(I(space[0])).Append("\" y=\"").Append(I(space[1]))
                .Append("\"/><a:chExt cx=\"").Append(L(Math.Max(0, (long)space[2] - space[0]))).Append("\" cy=\"").Append(L(Math.Max(0, (long)space[3] - space[1])))
                .Append("\"/></a:xfrm></xdr:grpSpPr>");
            foreach (Planned m in members)
            {
                int[] c = m.Shape.Child!;
                AppendObject(xml, ref id, m, c[0], c[1], Math.Max(0, (long)c[2] - c[0]), Math.Max(0, (long)c[3] - c[1]), picture);
            }

            xml.Append("</xdr:grpSp>");
            return;
        }

        ObjInfo o = _sheetFeatures.Objects[shape.Object];
        if (o.Type == 0x08)
        {
            if (picture(p.GetInt(ArtPropertyId.Pib)) is { } rid)
            {
                int number = ++id;
                xml.Append("<xdr:pic><xdr:nvPicPr>");
                AppendName(xml, number, shape, "Picture " + I(number - 1));
                xml.Append("<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"").Append(rid)
                    .Append("\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>");
                AppendTransform(xml, "a:xfrm", shape, left, top, width, height, fromSheet);
                xml.Append("</a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>");
            }

            return;
        }

        TextInfo? text = planned.Text;
        if (text is { Linked: true, Link: null })
        {
            Approximate("link of the text to a cell dropped", shape.Anchor);
        }

        bool textBox = o.Type == 0x06;
        int sp = ++id;
        xml.Append("<xdr:sp macro=\"\" textlink=\"").Append(Attribute(text?.Link ?? string.Empty)).Append("\"><xdr:nvSpPr>");
        AppendName(xml, sp, shape, (textBox ? "TextBox " : "Shape ") + I(sp - 1));
        xml.Append("<xdr:cNvSpPr").Append(textBox ? " txBox=\"1\"" : string.Empty).Append("/></xdr:nvSpPr><xdr:spPr>");
        AppendTransform(xml, "a:xfrm", shape, left, top, width, height, fromSheet);
        xml.Append("</a:xfrm><a:prstGeom prst=\"").Append(Geometry(shape)).Append("\"><a:avLst/></a:prstGeom>");
        AppendFillAndLine(xml, shape);
        xml.Append("</xdr:spPr>");
        AppendTextBody(xml, shape, text);
        xml.Append("</xdr:sp>");
    }

    private static int Narrow(long value) => (int)Math.Clamp(value, int.MinValue, int.MaxValue);

    private static void AppendMarker(StringBuilder xml, string tag, int col, long colOff, int row, long rowOff) =>
        xml.Append("<xdr:").Append(tag).Append("><xdr:col>").Append(I(col)).Append("</xdr:col><xdr:colOff>").Append(L(colOff)).Append("</xdr:colOff><xdr:row>").Append(I(row))
            .Append("</xdr:row><xdr:rowOff>").Append(L(rowOff)).Append("</xdr:rowOff></xdr:").Append(tag).Append('>');

    private long ColumnWidth(int column) => ColumnStart(column + 1) - ColumnStart(column);

    // Column widths are in characters of the default font (7 pixels each at 96 dpi, 9525 EMU a pixel); row heights are in points.
    private long ColumnEmu(int column)
    {
        foreach (ColumnProperties c in _sheet!.Columns)
        {
            if (column + 1 >= c.Min && column + 1 <= c.Max)
            {
                return (c.Flags & ColumnOptions.Hidden) != 0 ? 0 : (long)((c.Width * 7) + 0.5) * 9525;
            }
        }

        int chars = _sheetFeatures.DefColWidth >= 0 ? _sheetFeatures.DefColWidth : 8;
        return (chars * 7L + 12) / 8 * 8 * 9525;
    }

    private long RowEmu(int row)
    {
        RowData? r = _sheet!.Store.FindRow(row + 1);
        if (r is not null && (r.Flags & RowFlags.Hidden) != 0)
        {
            return 0;
        }

        double points = r is { Height: >= 0 } ? r.Height : _sheetFeatures.DefRowHeight > 0 ? _sheetFeatures.DefRowHeight / 20.0 : 12.75;
        return (long)(points * 12700);
    }

    private long ColumnStart(int column)
    {
        // Summed once per sheet: a file with many column records and many shapes must not cost one times the other.
        if (_sheetFeatures.ColumnStarts is not { } starts)
        {
            _sheetFeatures.ColumnStarts = starts = new long[CellColumns + 1];
            for (int c = 0; c < CellColumns; c++)
            {
                starts[c + 1] = starts[c] + ColumnEmu(c);
            }
        }

        return starts[Math.Clamp(column, 0, CellColumns)];
    }

    private long RowStart(int row)
    {
        // Rows are summed once per sheet: a drawing near the bottom of a sheet with many shapes must not cost rows times shapes.
        SheetFeatureData f = _sheetFeatures;
        List<long> starts = f.RowStarts;
        while (starts.Count <= row)
        {
            starts.Add(starts.Count == 0 ? 0 : starts[^1] + RowEmu(starts.Count - 1));
        }

        return starts[row];
    }

    // [MS-ODRAW] §2.4.24 MSOSPT and ECMA-376 Part 1 ST_ShapeType.
    private string Geometry(SheetShape shape)
    {
        string? preset = shape.Type switch
        {
            1 or 202 => "rect",
            2 => "roundRect",
            3 => "ellipse",
            4 => "diamond",
            5 => "triangle",
            6 => "rtTriangle",
            7 => "parallelogram",
            8 => "trapezoid",
            9 => "hexagon",
            10 => "octagon",
            11 => "plus",
            12 => "star5",
            13 => "rightArrow",
            61 => "wedgeRectCallout",
            62 => "wedgeRoundRectCallout",
            63 => "wedgeEllipseCallout",
            109 => "flowChartProcess",
            110 => "flowChartDecision",
            _ => null,
        };
        if (preset is null)
        {
            Approximate("shape outline written as a rectangle", shape.Anchor);
        }
        else if (shape.Properties.Has(ArtPropertyId.Adjust1))
        {
            Approximate("outline adjustments dropped", shape.Anchor);
        }

        return preset ?? "rect";
    }

    // OfficeArt defaults: a shape is filled white and outlined with a black 0.75 point line unless it says otherwise ([MS-ODRAW] §2.3.7, §2.3.8).
    private void AppendFillAndLine(StringBuilder xml, SheetShape shape)
    {
        ArtProperties p = shape.Properties;
        if (p.GetFlag(ArtPropertyId.FillBooleans, 0x10, true))
        {
            if (p.GetInt(ArtPropertyId.FillType) != 0)
            {
                Approximate("gradient, pattern or picture fill written as one colour", shape.Anchor);
            }

            AppendSolid(xml, p, ArtPropertyId.FillColor, ArtPropertyId.FillOpacity, "FFFFFF", shape.Anchor);
        }
        else
        {
            xml.Append("<a:noFill/>");
        }

        if (p.GetFlag(ArtPropertyId.LineBooleans, 0x08, true))
        {
            xml.Append("<a:ln w=\"").Append(I(Math.Clamp(p.GetInt(ArtPropertyId.LineWidth, 9525), 0, 20_116_800))).Append("\">");
            AppendSolid(xml, p, ArtPropertyId.LineColor, ArtPropertyId.LineOpacity, "000000", shape.Anchor);
            string? dash = p.GetInt(ArtPropertyId.LineDashing) switch
            {
                1 => "sysDash", 2 => "sysDot", 3 => "sysDashDot", 4 => "sysDashDotDot", 5 => "dot", 6 => "dash", 7 => "lgDash",
                8 => "dashDot", 9 => "lgDashDot", 10 => "lgDashDotDot", _ => null,
            };
            if (dash is not null)
            {
                xml.Append("<a:prstDash val=\"").Append(dash).Append("\"/>");
            }

            if (p.GetInt(ArtPropertyId.LineStyle) != 0)
            {
                Approximate("compound line written as a single line", shape.Anchor);
            }

            xml.Append("</a:ln>");
        }
        else
        {
            xml.Append("<a:ln><a:noFill/></a:ln>");
        }

        if (p.GetFlag(ArtPropertyId.ShadowBooleans, 0x02, false))
        {
            Approximate("shadow dropped", shape.Anchor);
        }

        if (p.Has(0x0382))
        {
            Approximate("hyperlink of the shape dropped", shape.Anchor);
        }
    }

    private void AppendSolid(StringBuilder xml, ArtProperties p, int colorId, int opacityId, string fallback, int[]? anchor)
    {
        string rgb = fallback;
        if (p.GetColor(colorId) is { } color)
        {
            if (ShapeColor(color) is { } known)
            {
                rgb = known;
            }
            else
            {
                Approximate("system or derived colour written as " + (fallback == "FFFFFF" ? "white" : "black"), anchor);
            }
        }

        xml.Append("<a:solidFill><a:srgbClr val=\"").Append(rgb).Append('"');
        int opacity = p.GetInt(opacityId, 0x10000);
        if (opacity is >= 0 and < 0x10000)
        {
            xml.Append("><a:alpha val=\"").Append(L(opacity * 100_000L / 0x10000)).Append("\"/></a:srgbClr></a:solidFill>");
        }
        else
        {
            xml.Append("/></a:solidFill>");
        }
    }

    // [MS-ODRAW] §2.2.2 OfficeArtCOLORREF. In a sheet a scheme or palette index is an index into the workbook's colour table.
    private string? ShapeColor(ArtColor color)
    {
        if (color.IsSystemIndex)
        {
            return null;
        }

        return color.IsSchemeIndex || (color.Flags & 0x01) != 0 ? PaletteColor(color.Red) : color.ToHex();
    }

    // [MS-XLS] §2.5.161 Icv: 8 to 63 are the palette, 64 the system text colour, 65 the system window colour.
    private string? PaletteColor(int icv)
    {
        uint? rgb = icv switch
        {
            >= 8 and < 64 when _palette is { } own => own[icv - 8],
            >= 0 and < 64 => ThemeColors.DefaultPalette[icv],
            64 => 0x000000,
            65 => 0xFFFFFF,
            _ => null,
        };
        return rgb?.ToString("X6", CultureInfo.InvariantCulture);
    }

    private void AppendTextBody(StringBuilder xml, SheetShape shape, TextInfo? text)
    {
        ArtProperties p = shape.Properties;
        xml.Append("<xdr:txBody><a:bodyPr wrap=\"").Append(p.GetInt(ArtPropertyId.WrapText) == 2 ? "none" : "square").Append('"');
        foreach ((int id, string attribute) in new[] { (ArtPropertyId.TextLeft, "lIns"), (ArtPropertyId.TextTop, "tIns"), (ArtPropertyId.TextRight, "rIns"), (ArtPropertyId.TextBottom, "bIns") })
        {
            if (p.Has(id))
            {
                xml.Append(' ').Append(attribute).Append("=\"").Append(I(Math.Clamp(p.GetInt(id), 0, 20_116_800))).Append('"');
            }
        }

        // [MS-XLS] §2.4.329 TxO: hAlignment in bits 1 to 3, vAlignment in bits 4 to 6, and rot.
        int flags = text?.Flags ?? 0x0012;
        xml.Append(" anchor=\"").Append(((flags >> 4) & 7) switch { 2 => "ctr", 3 => "b", 4 => "just", 7 => "dist", _ => "t" }).Append('"');
        string? vertical = text?.Rotation switch { 1 => "wordArtVert", 2 => "vert270", 3 => "vert", _ => null };
        if (vertical is not null)
        {
            xml.Append(" vert=\"").Append(vertical).Append('"');
        }

        xml.Append(p.GetFlag(ArtPropertyId.TextBooleans, 0x02, false) ? "><a:spAutoFit/></a:bodyPr>" : "/>").Append("<a:lstStyle/>");
        string align = ((flags >> 1) & 7) switch { 2 => "ctr", 3 => "r", 4 => "just", 7 => "dist", _ => "l" };
        string body = text?.Text ?? string.Empty;
        var runs = text?.Runs ?? [];
        int at = 0;
        int next = 0;
        int font = -1;
        while (true)
        {
            int end = body.IndexOfAny(['\r', '\n'], at);
            int stop = end < 0 ? body.Length : end;
            xml.Append("<a:p><a:pPr algn=\"").Append(align).Append("\"/>");
            while (true)
            {
                while (next < runs.Count && runs[next].Start <= at)
                {
                    font = runs[next++].Font;
                }

                if (at >= stop)
                {
                    break;
                }

                int to = next < runs.Count ? Math.Min(stop, runs[next].Start) : stop;
                if (to < stop && char.IsHighSurrogate(body[to - 1]))
                {
                    to++;
                }

                // A linked text that is one run is the field Excel writes for it (observed).
                bool field = text?.Link is not null && at == 0 && to == body.Length;
                xml.Append(field ? "<a:fld id=\"{00000000-0000-0000-0000-000000000001}\" type=\"TxLink\">" : "<a:r>");
                AppendRunProperties(xml, "rPr", font);
                xml.Append("<a:t>").Append(Characters(body.AsSpan(at, to - at))).Append(field ? "</a:t></a:fld>" : "</a:t></a:r>");
                at = to;
            }

            AppendRunProperties(xml, "endParaRPr", font);
            xml.Append("</a:p>");
            if (end < 0)
            {
                break;
            }

            at = end + (body[end] == '\r' && end + 1 < body.Length && body[end + 1] == '\n' ? 2 : 1);
        }

        xml.Append("</xdr:txBody>");
    }

    private void AppendRunProperties(StringBuilder xml, string tag, int index)
    {
        if (index < 0 || index >= _fonts.Count)
        {
            return;
        }

        FontInfo font = _fonts[index];
        xml.Append("<a:").Append(tag).Append(" sz=\"").Append(I(Math.Clamp(font.Height * 5, 100, 400_000))).Append('"');
        if (font.Weight >= 700)
        {
            xml.Append(" b=\"1\"");
        }

        if ((font.Flags & 2) != 0)
        {
            xml.Append(" i=\"1\"");
        }

        if (font.Underline != 0)
        {
            xml.Append(" u=\"").Append(font.Underline is 2 or 0x22 ? "dbl" : "sng").Append('"');
        }

        if ((font.Flags & 8) != 0)
        {
            xml.Append(" strike=\"sngStrike\"");
        }

        if (font.Script is 1 or 2)
        {
            xml.Append(" baseline=\"").Append(font.Script == 1 ? "30000" : "-25000").Append('"');
        }

        xml.Append('>');
        if (font.Color != 0x7FFF && PaletteColor(font.Color) is { } rgb)
        {
            xml.Append("<a:solidFill><a:srgbClr val=\"").Append(rgb).Append("\"/></a:solidFill>");
        }

        xml.Append("<a:latin typeface=\"").Append(Attribute(font.Name)).Append("\"/></a:").Append(tag).Append('>');
    }

    // Element and attribute text: XML 1.0 has no form for most control characters, U+FFFE or U+FFFF, so they are left out.
    private static string Characters(ReadOnlySpan<char> text)
    {
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c is not ('\uFFFE' or '\uFFFF'))
            {
                sb.Append(c);
            }
        }

        return Esc(sb.ToString());
    }

    private static string Attribute(string text) => Characters(text);
}
