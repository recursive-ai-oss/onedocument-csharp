using System.Runtime.CompilerServices;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Schema;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Spreadsheets.Biff;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests.Biff;

/// <summary>Text boxes and other drawn shapes of a legacy workbook: what each way out of it carries, and what it says it did not.</summary>
public class XlsShapeTests
{
    private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    private static readonly byte[][] Fonts =
    [
        XlsBuilder.Font("Arial"), XlsBuilder.Font("Arial"), XlsBuilder.Font("Arial"), XlsBuilder.Font("Arial"),
        XlsBuilder.Font("Courier New", 280, flags: 0x0A, color: 10, weight: 700, underline: 1),
    ];

    private static Workbook Open(byte[] file, out Defect[] defects)
    {
        var context = new OpenContext();
        Workbook wb = XlsConverter.ToWorkbook(XlsBuilder.Source(file), context);
        defects = [.. (DefectCollection)context.Defects];
        return wb;
    }

    private static string? Drawing(Workbook wb) =>
        wb.Package.FindPart("/xl/drawings/drawing1.xml") is { } part ? Encoding.UTF8.GetString(part.GetBytes().Span) : null;

    private static List<XElement> Shapes(Workbook wb)
    {
        string xml = Drawing(wb)!;
        Validate(xml);
        return [.. XDocument.Parse(xml, LoadOptions.PreserveWhitespace).Root!.Elements().Where(e => e.Element(Xdr + "sp") is not null)];
    }

    private static string Text(XElement anchor) =>
        string.Join("\n", anchor.Descendants(A + "p").Select(p => string.Concat(p.Descendants(A + "t").Select(t => t.Value))));

    private static string Message(LossReport loss, string code) => loss.Items.Single(i => i.Code == code).Message;

    // The legacy and OpenDocument writers leave their losses in ExportLoss; the others report to the sink they are given.
    private static byte[] Save(Workbook wb, OfficeFormat format, LossReport loss)
    {
        using var ms = new MemoryStream();
        if (format is OfficeFormat.Xls or OfficeFormat.Ods)
        {
            wb.SaveAs(ms, format);
            foreach (LossItem item in wb.ExportLoss?.Items ?? [])
            {
                loss.Report(item.Code, item.Feature, item.Count, item.Message);
            }
        }
        else
        {
            wb.SaveAs(ms, format, loss);
        }

        return ms.ToArray();
    }

    [Fact]
    public void ATextBoxKeepsItsTextPlaceAndCharacterFormatting()
    {
        var box = new XlsDrawn(Text: "Total due\nby <Friday> & no later")
        {
            Runs = [(0, 0), (6, 5), (9, 0)], // the font the file numbers 5 is the fifth record
            Anchor = [1, 512, 2, 128, 4, 0, 6, 0],
            Alignment = 0x0024, // centred, middle
            Properties = [(0x0181, 0x0000FFFF), (0x01C0, 0x00FF0000), (0x01CB, 25400), (0x0004, 15 << 16)],
        };
        using Workbook wb = Open(XlsDrawingBuilder.File([box], fonts: Fonts), out Defect[] defects);
        Assert.Empty(defects);
        Assert.True(wb.ImportLoss!.IsLossless, string.Join("; ", wb.ImportLoss.Items));
        XElement anchor = Assert.Single(Shapes(wb));
        Assert.Equal("Total due\nby <Friday> & no later", Text(anchor));
        Assert.Equal("twoCell", anchor.Attribute("editAs")!.Value);
        Assert.Equal(["1", "304800", "2", "80962"], anchor.Element(Xdr + "from")!.Elements().Select(e => e.Value));
        Assert.Equal("1", anchor.Descendants(Xdr + "cNvSpPr").Single().Attribute("txBox")!.Value);
        Assert.Equal("900000", anchor.Descendants(A + "xfrm").Single().Attribute("rot")!.Value);
        XElement properties = anchor.Descendants(Xdr + "spPr").Single();
        Assert.Equal("FFFF00", properties.Element(A + "solidFill")!.Element(A + "srgbClr")!.Attribute("val")!.Value);
        Assert.Equal("25400", properties.Element(A + "ln")!.Attribute("w")!.Value);
        Assert.Equal("0000FF", properties.Element(A + "ln")!.Descendants(A + "srgbClr").Single().Attribute("val")!.Value);
        Assert.Equal("ctr", anchor.Descendants(A + "bodyPr").Single().Attribute("anchor")!.Value);
        Assert.All(anchor.Descendants(A + "pPr"), p => Assert.Equal("ctr", p.Attribute("algn")!.Value));

        XElement run = anchor.Descendants(A + "r").Single(r => r.Value == "due");
        XElement rPr = run.Element(A + "rPr")!;
        Assert.Equal(("1400", "1", "1", "sng", "sngStrike"), (rPr.Attribute("sz")!.Value, rPr.Attribute("b")!.Value, rPr.Attribute("i")!.Value, rPr.Attribute("u")!.Value, rPr.Attribute("strike")!.Value));
        Assert.Equal("FF0000", rPr.Descendants(A + "srgbClr").Single().Attribute("val")!.Value);
        Assert.Equal("Courier New", rPr.Element(A + "latin")!.Attribute("typeface")!.Value);
    }

    [Fact]
    public void OtherShapesWithTextAreCarriedAndEveryOtherObjectIsNamed()
    {
        XlsDrawn[] shapes =
        [
            new(ObjectType: 0x02, ShapeType: 1, Text: "in a rectangle") { Anchor = [0, 0, 1, 0, 2, 0, 3, 0] },
            new(ObjectType: 0x01, ShapeType: 20) { Anchor = [3, 0, 1, 0, 4, 0, 2, 0] },
            new(ObjectType: 0x02, ShapeType: 1) { Anchor = [1, 0, 3, 0, 2, 0, 4, 0] },
            new(ObjectType: 0x07, ShapeType: 201, Text: "press") { Anchor = [1, 0, 5, 0, 2, 0, 6, 0] },
            new(ObjectType: 0x00) { Anchor = [1, 0, 7, 0, 2, 0, 9, 0], Members = [new(ObjectType: 0x01, ShapeType: 20), new(ObjectType: 0x02, ShapeType: 1)] },
            new(Text: "linked") { Linked = true, Anchor = [5, 0, 0, 0, 7, 0, 2, 0] },
        ];
        using Workbook wb = Open(XlsDrawingBuilder.File(shapes, "My Data"), out Defect[] defects);
        Assert.Empty(defects);
        Assert.Equal(["in a rectangle", "linked"], Shapes(wb).Select(Text));
        LossReport loss = wb.ImportLoss!;
        string lost = Message(loss, "loss.drawing-shapes");
        Assert.Contains("line or connector at 'My Data'!D2", lost, StringComparison.Ordinal);
        Assert.Contains("rectangle at 'My Data'!B4", lost, StringComparison.Ordinal);
        Assert.Contains("line or connector in a group at 'My Data'!B8", lost, StringComparison.Ordinal);
        Assert.Contains("rectangle in a group at 'My Data'!B8", lost, StringComparison.Ordinal);
        Assert.Equal(4, loss.CountOf("loss.drawing-shapes"));
        Assert.Contains("button at 'My Data'!B6", Message(loss, "loss.form-controls"), StringComparison.Ordinal);
        Assert.Equal("$L$1", Shapes(wb)[1].Element(Xdr + "sp")!.Attribute("textlink")!.Value);
        Assert.Equal(0, loss.CountOf("loss.drawing-shape-details"));
    }

    [Fact]
    public void AnObjectWithoutAShapeIsStillReported()
    {
        byte[] file = XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S",
        [
            XlsDrawingBuilder.Obj(0x06, 1),
            .. XlsDrawingBuilder.Text(new XlsDrawn(Text: "nowhere to go")),
        ])]));
        using Workbook wb = Open(file, out _);
        Assert.Contains("text box with text without a shape at S (no anchor)", Message(wb.ImportLoss!, "loss.drawing-shapes"), StringComparison.Ordinal);
    }

    public static TheoryData<int, int> Cuts()
    {
        // Which record of the text is damaged (0 the TxO, 1 the characters, 2 the runs) and how many of its bytes are kept; -1 leaves it out.
        var data = new TheoryData<int, int> { { 0, 8 }, { 0, 13 }, { 1, -1 }, { 1, 4 }, { 2, -1 }, { 2, 6 } };
        return data;
    }

    [Theory]
    [MemberData(nameof(Cuts))]
    public void ADamagedTextObjectIsALocatedDefect(int record, int keep)
    {
        var box = new XlsDrawn(Text: "some words") { Runs = [(0, 0), (5, 1)] };
        byte[][] records = XlsDrawingBuilder.Records(box);
        int at = records.Length - 3 + record;
        records[at] = keep < 0 ? [] : XlsBuilder.Rec(record == 0 ? 0x01B6 : 0x003C, records[at][4..(4 + keep)]);
        if (record == 1 && keep < 0)
        {
            records[at + 1] = [];
        }

        byte[] file = XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S", records)]));
        using Workbook wb = Open(file, out Defect[] defects);
        Defect defect = Assert.Single(defects, d => d.Code == "biff.text-object-damaged");
        Assert.True(defect.Location.Offset > 0);
        Assert.Single(Shapes(wb)); // the box stays, with what could be read
    }

    [Fact]
    public void RunsOutOfOrderAndAFontTheFileDoesNotHaveDoNotStopTheRead()
    {
        var box = new XlsDrawn(Text: "some words") { Runs = [(5, 0), (2, 900)] };
        using Workbook wb = Open(XlsDrawingBuilder.File([box]), out Defect[] defects);
        Assert.Contains(defects, d => d.Code == "biff.text-object-damaged");
        Assert.Equal("some words", Text(Assert.Single(Shapes(wb))));
    }

    [Fact]
    public void SavedAsXlsAgainTheBoxReadsBackAsItWas()
    {
        var box = new XlsDrawn(Text: "Total due\nby Friday")
        {
            Runs = [(0, 0), (6, 5), (9, 0)],
            Anchor = [1, 512, 2, 128, 4, 256, 6, 64],
            AnchorFlags = 2,
            Alignment = 0x0036,
            Properties = [(0x0181, 0x0000FFFF), (0x01C0, 0x00FF0000), (0x01CB, 25400)],
        };
        using Workbook wb = Open(XlsDrawingBuilder.File([box, new(ObjectType: 0x02, ShapeType: 1, Text: "second")], fonts: Fonts), out _);
        var loss = new LossReport();
        byte[] saved = Save(wb, OfficeFormat.Xls, loss);
        Assert.True(loss.IsLossless, string.Join("; ", loss.Items));
        using Workbook back = Open(saved, out Defect[] defects);
        Assert.Empty(defects);
        Assert.True(back.ImportLoss!.IsLossless, string.Join("; ", back.ImportLoss.Items));
        Assert.Equal(WithoutNames(Drawing(wb)!), WithoutNames(Drawing(back)!));
    }

    // The writer names each font by face and the reader numbers shapes anew; everything else must be the same.
    private static string WithoutNames(string xml) => System.Text.RegularExpressions.Regex.Replace(xml, " name=\"[^\"]*\"", string.Empty);

    [Fact]
    public void NotesAndTextBoxesShareADrawing()
    {
        byte[] note = XlsBuilder.Rec(0x001C, new Bytes().U16(2).U16(2).U16(0).U16(2).Long8("me").U8(0));
        byte[] file = XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S",
        [
            .. XlsDrawingBuilder.Records(new XlsDrawn(Text: "box"), new XlsDrawn(ObjectType: 0x19, Text: "a note")),
            note,
        ])]));
        using Workbook wb = Open(file, out _);
        var loss = new LossReport();
        using Workbook back = Open(Save(wb, OfficeFormat.Xls, loss), out Defect[] defects);
        Assert.Empty(defects);
        Assert.True(loss.IsLossless && back.ImportLoss!.IsLossless, string.Join("; ", loss.Items.Concat(back.ImportLoss!.Items)));
        Assert.Contains("a note", Encoding.UTF8.GetString(back.Package.FindPart("/xl/comments1.xml")!.GetBytes().Span), StringComparison.Ordinal);
        Assert.Equal("box", Text(Assert.Single(Shapes(back))));
    }

    [Fact]
    public void SavedAsXlsbTheBoxStaysAndSavedAsOdsItIsNamed()
    {
        using Workbook wb = Open(XlsDrawingBuilder.File([new(Text: "kept")]), out _);
        var loss = new LossReport();
        using (Workbook binary = Workbook.Open(new MemoryStream(Save(wb, OfficeFormat.Xlsb, loss))))
        {
            Assert.True(loss.IsLossless, string.Join("; ", loss.Items));
            using Workbook again = Workbook.Open(new MemoryStream(Save(binary, OfficeFormat.Xlsx, loss)));
            Assert.Equal("kept", Text(Assert.Single(Shapes(again))));
        }

        var ods = new LossReport();
        Save(wb, OfficeFormat.Ods, ods);
        Assert.Contains("text box at S!B2", Message(ods, "loss.drawing-shapes"), StringComparison.Ordinal);
    }

    // A group, a group inside it turned by 40 degrees, a member turned by 90, a picture, and a line that has no text.
    private static XlsDrawn[] Grouped() =>
    [
        new(ObjectType: 0x00)
        {
            Name = "outer",
            Anchor = [1, 0, 1, 0, 5, 0, 9, 0],
            Space = [1000, 2000, 5000, 6000],
            Members =
            [
                new(ObjectType: 0x00)
                {
                    Name = "inner",
                    Child = [1000, 2000, 3000, 4000],
                    Space = [0, 0, 400, 400],
                    Properties = [(0x0004, 40u << 16)],
                    Members = [new(Text: "deep") { Name = "a", Child = [0, 0, 200, 100] }],
                },
                new(ObjectType: 0x02, ShapeType: 1, Text: "upright") { Name = "b", Child = [3000, 2000, 3400, 3000], Properties = [(0x0004, 90u << 16)] },
                new(ObjectType: 0x01, ShapeType: 20) { Name = "rule", Child = [1000, 5000, 5000, 5000] },
                new(ObjectType: 0x08, ShapeType: 75) { Name = "logo", Child = [4000, 4000, 5000, 6000], Properties = [(0x4104, 1)] },
            ],
        },
        new(Text: "after") { Anchor = [1, 0, 12, 0, 3, 0, 14, 0] },
    ];

    private static byte[][] PictureStore()
    {
        static byte[] Escher(int version, int instance, int type, byte[] data) => [.. new Bytes().U16((instance << 4) | version).U16(type).U32((uint)data.Length).ToArray(), .. data];
        byte[] blip = Escher(0, 0x6E0, 0xF01E, [.. new byte[17], 137, 80, 78, 71]);
        return [XlsBuilder.Rec(0x00EB, Escher(0xF, 0, 0xF000, Escher(0xF, 1, 0xF001, Escher(2, 6, 0xF007, [.. new byte[36], .. blip]))))];
    }

    // A part per shape would repeat the picture's bytes once for each of them in every file written from the workbook.
    [Fact]
    public void ShapesThatShowOnePictureShareOneMediaPart()
    {
        XlsDrawn[] shapes = [.. Enumerable.Range(0, 200).Select(_ => new XlsDrawn(ObjectType: 0x08, ShapeType: 75) { Properties = [(0x4104, 1)] })];
        byte[] file = XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S", XlsDrawingBuilder.Records(shapes))], extraGlobals: PictureStore()));
        using Workbook wb = Open(file, out _);
        Assert.Single(wb.Package.Parts, p => p.Name.StartsWith("/xl/media/", StringComparison.Ordinal));
        Assert.Equal(200, XDocument.Parse(Drawing(wb)!).Descendants(Xdr + "pic").Count());
    }

    private static string Transform(XElement element)
    {
        XElement x = element.Elements().First(e => e.Name.LocalName is "spPr" or "grpSpPr").Element(A + "xfrm")!;
        return string.Join(' ', x.Elements().SelectMany(e => e.Attributes()).Select(a => a.Value)) + " rot " + (x.Attribute("rot")?.Value ?? "0");
    }

    private static void AssertGrouped(Workbook wb)
    {
        string xml = Drawing(wb)!;
        Validate(xml);
        XElement outer = XDocument.Parse(xml).Descendants(Xdr + "grpSp").First();
        XElement inner = outer.Element(Xdr + "grpSp")!;
        Dictionary<string, XElement> byName = outer.DescendantsAndSelf().Where(e => e.Name == Xdr + "sp" || e.Name == Xdr + "grpSp" || e.Name == Xdr + "pic")
            .ToDictionary(e => e.Elements().First().Element(Xdr + "cNvPr")!.Attribute("name")!.Value);
        Assert.Equal(["a", "b", "inner", "logo", "outer"], byName.Keys.Order(StringComparer.Ordinal));
        Assert.Same(byName["a"].Parent, inner);
        Assert.EndsWith(" 1000 2000 4000 4000 rot 0", Transform(outer), StringComparison.Ordinal); // the space of the members
        Assert.Equal("1000 2000 2000 2000 0 0 400 400 rot 2400000", Transform(inner));
        Assert.Equal("0 0 200 100 rot 0", Transform(byName["a"]));
        Assert.Equal("2700 2300 1000 400 rot 5400000", Transform(byName["b"])); // stored turned, written upright about the same centre
        Assert.Equal("4000 4000 1000 2000 rot 0", Transform(byName["logo"]));
        Assert.Equal("deep", string.Concat(byName["a"].Descendants(A + "t").Select(t => t.Value)));
    }

    [Theory]
    [InlineData(int.MaxValue, false)]
    [InlineData(2, false)]
    [InlineData(int.MaxValue, true)]
    public void GroupsStayGroupsWithTheirTextAndPlaces(int continuedFrom, bool shortLengths)
    {
        // The last case is a group that follows a shape whose containers do not count it, as Excel writes some drawings.
        XlsDrawn[] shapes = shortLengths ? [new(Text: "before"), .. Grouped()] : Grouped();
        byte[] file = XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S", XlsDrawingBuilder.Records(continuedFrom, shapes, shortLengths))], extraGlobals: PictureStore()));
        using Workbook wb = Open(file, out Defect[] defects);
        Assert.Empty(defects);
        AssertGrouped(wb);
        Assert.Contains("line or connector \"rule\" in a group at S!B2", Message(wb.ImportLoss!, "loss.drawing-shapes"), StringComparison.Ordinal);
        Assert.Equal(1, wb.ImportLoss!.CountOf("loss.drawing-shapes"));

        // Saved as .xls the groups are still groups; the picture is the one thing that writer does not take.
        var loss = new LossReport();
        using Workbook back = Open(Save(wb, OfficeFormat.Xls, loss), out defects);
        Assert.Empty(defects);
        Assert.All(loss.Items, i => Assert.Equal("loss.pictures", i.Code));
        Assert.True(back.ImportLoss!.IsLossless, string.Join("; ", back.ImportLoss.Items));
        XElement outer = XDocument.Parse(Drawing(back)!).Descendants(Xdr + "grpSp").First();
        Assert.Equal(
            XDocument.Parse(Drawing(wb)!).Descendants(Xdr + "grpSp").First().Descendants(Xdr + "sp").Select(Transform),
            outer.Descendants(Xdr + "sp").Select(Transform));
        Assert.Equal("1000 2000 2000 2000 0 0 400 400 rot 2400000", Transform(outer.Element(Xdr + "grpSp")!));
    }

    [Fact]
    public void ALinkToACellIsKeptAndAMacroAndTheNameOfADroppedShapeAreReported()
    {
        XlsDrawn[] shapes =
        [
            new(Text: "linked value") { Name = "link", Linked = true },
            new(Text: "button-like") { Name = "go", Macro = 1 },
            new(ObjectType: 0x02, ShapeType: 1) { Name = "blank", Anchor = [6, 0, 1, 0, 7, 0, 2, 0] },
        ];
        byte[] name = XlsBuilder.Rec(0x0018, new Bytes().U16(0x0E).U8(0).U8(4).U16(0).U16(0).U16(0).U8(0).U8(0).U8(0).U8(0).U8(0).Raw("DoIt"u8.ToArray()));
        using Workbook wb = Open(XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S", XlsDrawingBuilder.Records(shapes))], extraGlobals: [name])), out _);
        Assert.Equal(["$L$1", string.Empty], Shapes(wb).Select(a => a.Element(Xdr + "sp")!.Attribute("textlink")!.Value));
        Assert.Equal("TxLink", XDocument.Parse(Drawing(wb)!).Descendants(A + "fld").Single().Attribute("type")!.Value);
        Assert.Contains("macro DoIt of \"go\" dropped at S!B2", Message(wb.ImportLoss!, "loss.drawing-shape-details"), StringComparison.Ordinal);
        Assert.Contains("rectangle \"blank\" at S!G2", Message(wb.ImportLoss!, "loss.drawing-shapes"), StringComparison.Ordinal);

        var loss = new LossReport();
        using Workbook back = Open(Save(wb, OfficeFormat.Xls, loss), out Defect[] defects);
        Assert.Empty(defects);
        Assert.True(loss.IsLossless, string.Join("; ", loss.Items));
        Assert.Equal("$L$1", Shapes(back)[0].Element(Xdr + "sp")!.Attribute("textlink")!.Value);
    }

    [Fact]
    public void ADropDownThatIsNotAFilterArrowIsAControl()
    {
        byte[] file = XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S",
        [
            XlsDrawingBuilder.Obj(0x14, 1, flags: 0x2101), // added by a filter
            XlsDrawingBuilder.Obj(0x14, 2, flags: 0x4211),
        ])]));
        using Workbook wb = Open(file, out _);
        Assert.Equal(1, wb.ImportLoss!.CountOf("loss.form-controls"));
        Assert.Contains("drop-down list", Message(wb.ImportLoss, "loss.form-controls"), StringComparison.Ordinal);
    }

    private static byte[] Continued(XlsDrawn[] shapes, params byte[][] globals) => XlsBuilder.InCompoundFile(XlsBuilder.Workbook(
        [("S", XlsDrawingBuilder.Records(2, shapes))], extraGlobals: globals));

    private static XlsDrawn[] Many() => [.. Enumerable.Range(0, 9).Select(n => new XlsDrawn(Text: "box " + n + (n == 4 ? new string('\u4e2d', 30) : string.Empty))
    {
        Anchor = [1, 0, (3 * n) + 1, 0, 3, 0, (3 * n) + 3, 0],
        Properties = [(0x0004, (uint)(n * 10) << 16)],
    })];

    [Fact]
    public void ADrawingThatGoesOnInContinueRecordsKeepsEveryShape()
    {
        using Workbook wb = Open(Continued(Many()), out Defect[] defects);
        Assert.Empty(defects);
        Assert.True(wb.ImportLoss!.IsLossless, string.Join("; ", wb.ImportLoss.Items));
        string[] texts = [.. Many().Select(s => s.Text!)];
        Assert.Equal(texts, Shapes(wb).Select(Text));

        // And through the legacy writer and back.
        var loss = new LossReport();
        using Workbook back = Open(Save(wb, OfficeFormat.Xls, loss), out defects);
        Assert.Empty(defects);
        Assert.True(loss.IsLossless && back.ImportLoss!.IsLossless, string.Join("; ", loss.Items.Concat(back.ImportLoss!.Items)));
        Assert.Equal(texts, Shapes(back).Select(Text));
    }

    [Fact]
    public void ASheetWithPicturesNotesChartsAndControlsInAContinuedDrawingAccountsForEveryObject()
    {
        static byte[] Escher(int version, int instance, int type, byte[] data) => [.. new Bytes().U16((instance << 4) | version).U16(type).U32((uint)data.Length).ToArray(), .. data];
        byte[] blip = Escher(0, 0x6E0, 0xF01E, [.. new byte[17], 137, 80, 78, 71]);
        byte[] store = Escher(0xF, 0, 0xF000, Escher(0xF, 1, 0xF001, Escher(2, 6, 0xF007, [.. new byte[36], .. blip])));
        XlsDrawn[] shapes =
        [
            new(Text: "first"),
            new(ObjectType: 0x08, ShapeType: 75) { Properties = [(0x4104, 1)] },
            new(ObjectType: 0x05, ShapeType: 201),
            new(ObjectType: 0x07, ShapeType: 201, Text: "press"),
            new(ObjectType: 0x19, Text: "a note"),
            new(Text: "split text"),
            new(ObjectType: 0x0B, ShapeType: 201, Text: "tick"),
            new(ObjectType: 0x08, ShapeType: 75) { Properties = [(0x4104, 1)] },
            new(Text: "last"),
        ];
        List<byte[]> records = [.. XlsDrawingBuilder.Records(1, shapes)];

        // The chart's own substream stands after its object record, and one long text is cut into two records.
        int chart = records.FindIndex(r => r[0] == 0x5D && r[8] == 0x05);
        records.InsertRange(chart + 1, [XlsBuilder.Bof(8, 0x20), XlsBuilder.Eof()]);
        int split = records.FindIndex(r => r[0] == 0x3C && Encoding.Latin1.GetString(r).Contains("split text", StringComparison.Ordinal));
        records[split] = XlsBuilder.Rec(0x003C, new Bytes().U8(0).Raw("split "u8.ToArray()));
        records.Insert(split + 1, XlsBuilder.Rec(0x003C, new Bytes().U8(0).Raw("text"u8.ToArray())));
        records.Add(XlsBuilder.Rec(0x001C, new Bytes().U16(2).U16(2).U16(0).U16(5).Long8("me").U8(0)));

        using Workbook wb = Open(XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S", [.. records])], extraGlobals: [XlsBuilder.Rec(0x00EB, store)])), out Defect[] defects);
        Assert.Empty(defects);
        Assert.Equal(["first", "split text", "last"], Shapes(wb).Select(Text));
        Assert.Equal(2, XDocument.Parse(Drawing(wb)!).Descendants(Xdr + "pic").Count());
        Assert.Contains("a note", Encoding.UTF8.GetString(wb.Package.FindPart("/xl/comments1.xml")!.GetBytes().Span), StringComparison.Ordinal);
        LossReport loss = wb.ImportLoss!;
        Assert.Equal(1, loss.CountOf("loss.charts"));
        Assert.Equal(1, loss.CountOf("loss.drawing-shapes"));
        Assert.Equal(2, loss.CountOf("loss.form-controls"));
        Assert.Equal(0, loss.CountOf("loss.pictures"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ShapesTheDrawingCountsButThatAreNotFoundAreReported(bool cutOnly)
    {
        byte[][] records = XlsDrawingBuilder.Records(2, Many());
        // Leave out everything from the fifth shape on, or one shape in the middle.
        int fifth = records.Select((r, i) => (r, i)).Where(x => x.r[0] == 0x5D).ElementAt(4).i - 1;
        byte[][] damaged = cutOnly ? records[..fifth] : [.. records[..fifth], .. records[(fifth + 1)..]];
        using Workbook wb = Open(XlsBuilder.InCompoundFile(XlsBuilder.Workbook([("S", damaged)])), out Defect[] defects);
        Assert.True(Shapes(wb).Count < 9);
        Assert.False(wb.ImportLoss!.IsLossless);
        if (cutOnly)
        {
            Assert.Single(defects, d => d.Code == "biff.drawing-shapes-missing");
            Assert.Equal(5, wb.ImportLoss.CountOf("loss.drawing-shapes"));
        }
    }

    // Excel writes a large picture store as two records of the same type before the CONTINUE records.
    [Fact]
    public void APictureStoreSplitOverTwoRecordsKeepsItsPictures()
    {
        static byte[] Escher(int version, int instance, int type, byte[] data) => [.. new Bytes().U16((instance << 4) | version).U16(type).U32((uint)data.Length).ToArray(), .. data];
        byte[] png = [137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3, 4];
        byte[] blip = Escher(0, 0x6E0, 0xF01E, [.. new byte[17], .. png]);
        byte[] bse = Escher(2, 6, 0xF007, [.. new byte[36], .. blip]);
        byte[] store = Escher(0xF, 0, 0xF000, Escher(0xF, 1, 0xF001, bse));
        byte[][] globals = [XlsBuilder.Rec(0x00EB, store[..20]), XlsBuilder.Rec(0x00EB, store[20..50]), XlsBuilder.Rec(0x003C, store[50..])];
        var picture = new XlsDrawn(ObjectType: 0x08, ShapeType: 75) { Properties = [(0x4104, 1)] };
        using Workbook wb = Open(Continued([new(Text: "a"), new(Text: "b"), picture], globals), out Defect[] defects);
        Assert.Empty(defects);
        Assert.True(wb.ImportLoss!.IsLossless, string.Join("; ", wb.ImportLoss.Items));
        Assert.Equal(png, wb.Package.FindPart("/xl/media/image1.png")!.GetBytes().ToArray());
    }

    private static readonly Lazy<XmlSchemaSet> Schemas = new(Load);

    private static string Here([CallerFilePath] string here = "") => here;

    private static void Validate(string xml)
    {
        var errors = new List<string>();
        XDocument.Parse(xml).Validate(Schemas.Value, (_, e) => errors.Add(e.Message));
        Assert.Empty(errors);
    }

    private static XmlSchemaSet Load()
    {
        string root = Path.GetFullPath(Path.Combine(Path.GetDirectoryName(Here())!, "../../.."));
        var set = new XmlSchemaSet { XmlResolver = new XmlUrlResolver() };
        foreach (string file in new[] { "dml-spreadsheetDrawing.xsd", "dml-main.xsd", "shared-relationshipReference.xsd" })
        {
            set.Add(null, Path.Combine(root, "schemas/ecma376/transitional", file));
        }

        set.Compile();
        Assert.True(set.GlobalElements.Contains(new XmlQualifiedName("wsDr", Xdr.NamespaceName)));
        return set;
    }
}
