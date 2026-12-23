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
            new(ObjectType: 0x00) { Anchor = [1, 0, 7, 0, 2, 0, 9, 0], Members = [new(Text: "grouped"), new(ObjectType: 0x02, ShapeType: 1)] },
            new(Text: "linked") { Linked = true, Anchor = [5, 0, 0, 0, 7, 0, 2, 0] },
        ];
        using Workbook wb = Open(XlsDrawingBuilder.File(shapes, "My Data"), out Defect[] defects);
        Assert.Empty(defects);
        Assert.Equal(["in a rectangle", "linked"], Shapes(wb).Select(Text));
        LossReport loss = wb.ImportLoss!;
        string lost = Message(loss, "loss.drawing-shapes");
        Assert.Contains("line at 'My Data'!D2", lost, StringComparison.Ordinal);
        Assert.Contains("rectangle at 'My Data'!B4", lost, StringComparison.Ordinal);
        Assert.Contains("group of 2 shapes (1 with text) at 'My Data'!B8", lost, StringComparison.Ordinal);
        Assert.Equal(3, loss.CountOf("loss.drawing-shapes"));
        Assert.Contains("button at 'My Data'!B6", Message(loss, "loss.form-controls"), StringComparison.Ordinal);
        Assert.Contains("link of the text to a cell dropped at 'My Data'!F1", Message(loss, "loss.drawing-shape-details"), StringComparison.Ordinal);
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
