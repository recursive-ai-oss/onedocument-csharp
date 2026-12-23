using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

/// <summary>A region takes away everything the file stores because of its content, or the output is not verified.</summary>
public sealed class RegionRemovalTests
{
    static RegionRemovalTests()
    {
        DocumentFormats.Register(FormatRegistry.Default);
        SpreadsheetFormats.Register(FormatRegistry.Default);
        PresentationFormats.Register(FormatRegistry.Default);
    }

    private const string X = "QUOKKA4419";
    private const string Sml = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Pml = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string Dml = "application/vnd.openxmlformats-officedocument.drawingml.";
    private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private const string C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string Cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    private const string Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";

    // ---- workbooks

    private static string Str(string address, string text) => $"<c r=\"{address}\" t=\"inlineStr\"><is><t>{text}</t></is></c>";

    private static byte[] Book(string sheet1, string afterData = "", Action<PackageBuilder>? extra = null, string names = "", string? sheet2 = null, string workbookAfter = "")
    {
        var b = new PackageBuilder();
        string second = sheet2 is null ? string.Empty : "<sheet name=\"Other\" sheetId=\"2\" r:id=\"rId2\"/>";
        b.Add("/xl/workbook.xml", Sml + "sheet.main+xml", $"<workbook xmlns=\"{S}\" xmlns:r=\"{R}\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/>{second}</sheets>{(names.Length > 0 ? "<definedNames>" + names + "</definedNames>" : string.Empty)}{workbookAfter}</workbook>")
            .Add("/xl/worksheets/sheet1.xml", Sml + "worksheet+xml", $"<worksheet xmlns=\"{S}\" xmlns:r=\"{R}\"><sheetData>{sheet1}</sheetData>{afterData}</worksheet>")
            .Rel(null, "rId1", "officeDocument", "xl/workbook.xml")
            .Rel("/xl/workbook.xml", "rId1", "worksheet", "worksheets/sheet1.xml");
        if (sheet2 is not null)
        {
            b.Add("/xl/worksheets/sheet2.xml", Sml + "worksheet+xml", $"<worksheet xmlns=\"{S}\"><sheetData>{sheet2}</sheetData></worksheet>")
                .Rel("/xl/workbook.xml", "rId2", "worksheet", "worksheets/sheet2.xml");
        }

        extra?.Invoke(b);
        return b.Build();
    }

    private static (RedactionReport Report, byte[] Output, string Text) Cells(byte[] input, params (string Sheet, string Range)[] regions)
    {
        var plan = new RedactionPlan();
        foreach ((string sheet, string range) in regions)
        {
            plan.Regions.Add(new CellRangeRegion(sheet, range));
        }

        using Workbook wb = Workbook.Open(new MemoryStream(input));
        using var output = new MemoryStream();
        RedactionReport report = wb.Redact(plan, output);
        byte[] bytes = output.ToArray();
        using (Workbook.Open(new MemoryStream(bytes)))
        {
        }

        return (report, bytes, All(bytes));
    }

    // The XML of every entry.
    private static string All(byte[] zip)
    {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(zip));
        var sb = new StringBuilder();
        foreach (System.IO.Compression.ZipArchiveEntry e in archive.Entries)
        {
            using var reader = new StreamReader(e.Open());
            sb.Append('\n').Append(e.FullName).Append('\n').Append(reader.ReadToEnd());
        }

        return sb.ToString();
    }

    private static void Gone(RedactionReport report, string text, string secret = X)
    {
        Assert.DoesNotContain(secret, text, StringComparison.OrdinalIgnoreCase);
        Assert.True(report.Verified, string.Join("; ", report.Gaps.Select(static g => g.Code + " " + g.Location + " " + g.Message)));
    }

    [Theory]
    [InlineData("<row><c t=\"inlineStr\"><is><t>QUOKKA4419</t></is></c></row>", "A1")]
    [InlineData("<row r=\"1\"><c t=\"inlineStr\"><is><t>QUOKKA4419</t></is></c></row>", "A1")]
    [InlineData("<row><c t=\"inlineStr\"><is><t>kept</t></is></c></row><row><c/><c t=\"inlineStr\"><is><t>QUOKKA4419</t></is></c></row>", "B2")]
    [InlineData("<row r=\"3\"><c r=\"B3\"/><c t=\"inlineStr\"><is><t>QUOKKA4419</t></is></c></row>", "C3")]
    public void CellsWithoutAnAddressAreFoundByTheirPlace(string rows, string range)
    {
        var (report, _, text) = Cells(Book(rows), ("Sheet1", range));
        Gone(report, text);
    }

    [Fact]
    public void ARegionThatRemovesNothingIsNotVerified()
    {
        var (report, _, _) = Cells(Book("<row r=\"1\">" + Str("A1", X) + "</row>"), ("Sheet1", "D4:E5"));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-failed");
    }

    [Fact]
    public void ARegionReportsTheCellsItResolvedTo()
    {
        var (report, _, text) = Cells(Book("<row r=\"1\">" + Str("A1", X) + Str("B1", "kept") + "</row>", "<mergeCells count=\"1\"><mergeCell ref=\"A1:A2\"/></mergeCells>"), ("Sheet1", "A2"));
        Gone(report, text);
        RedactedItem item = Assert.Single(report.Items, static i => i.Category == "region");
        Assert.Equal(("/xl/worksheets/sheet1.xml!Sheet1!A1:A2", 1), (item.Location, item.Count));
    }

    private static Action<PackageBuilder> Table(string columns, string reference, string attributes = "", string filter = "") => b => b
        .Add("/xl/tables/table1.xml", Sml + "table+xml", $"<table xmlns=\"{S}\" id=\"1\" name=\"Orders\" displayName=\"Orders\" ref=\"{reference}\"{attributes}>{filter}<tableColumns count=\"2\">{columns}</tableColumns></table>")
        .Rel("/xl/worksheets/sheet1.xml", "rId1", "table", "../tables/table1.xml");

    [Fact]
    public void ATableHeaderAndItsColumnNameAreRenamedTogether()
    {
        byte[] input = Book(
            "<row r=\"1\">" + Str("A1", X) + Str("B1", "Total") + "</row>"
            + "<row r=\"2\"><c r=\"A2\"><v>5</v></c><c r=\"B2\"><f>Orders[[#This Row],[QUOKKA4419]]*2</f><v>10</v></c></row>"
            + "<row r=\"3\"><c r=\"D3\"><f>SUM(Orders[QUOKKA4419])</f><v>5</v></c></row>",
            "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>",
            Table($"<tableColumn id=\"1\" name=\"{X}\"/><tableColumn id=\"2\" name=\"Total\"><calculatedColumnFormula>Orders[[#This Row],[{X}]]*2</calculatedColumnFormula></tableColumn>", "A1:B2"),
            names: $"<definedName name=\"all\">Orders[{X}]</definedName>");
        var (report, _, text) = Cells(input, ("Sheet1", "A1"));
        Gone(report, text);
        Assert.Contains("name=\"Redacted1\"", text, StringComparison.Ordinal);
        Assert.Contains("<is><t>Redacted1</t></is>", text, StringComparison.Ordinal);
        Assert.Contains("SUM(Orders[Redacted1])", text, StringComparison.Ordinal);
        Assert.Contains("Orders[[#This Row],[Redacted1]]*2", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ColumnFormulasAndTotalsLabelsOfRemovedCellsGo()
    {
        byte[] input = Book(
            "<row r=\"1\">" + Str("A1", "a") + Str("B1", "b") + "</row><row r=\"2\"><c r=\"A2\" t=\"str\"><f>\"QUOKKA4419\"</f><v>QUOKKA4419</v></c></row><row r=\"3\">" + Str("A3", X) + "</row>",
            "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>",
            Table($"<tableColumn id=\"1\" name=\"a\" totalsRowLabel=\"{X}\"><calculatedColumnFormula>\"{X}\"</calculatedColumnFormula></tableColumn><tableColumn id=\"2\" name=\"b\"/>", "A1:B3", " totalsRowCount=\"1\""));
        var (report, _, text) = Cells(input, ("Sheet1", "A2:A3"));
        Gone(report, text);
    }

    [Theory]
    [InlineData("<filters><filter val=\"QUOKKA4419\"/></filters>")]
    [InlineData("<customFilters><customFilter val=\"QUOKKA4419\"/></customFilters>")]
    public void FilterCriteriaAndSortListsGoWithTheirValues(string criteria)
    {
        byte[] input = Book(
            "<row r=\"1\">" + Str("A1", "Name") + "</row><row r=\"2\">" + Str("A2", X) + "</row>",
            $"<autoFilter ref=\"A1:A2\"><filterColumn colId=\"0\">{criteria}</filterColumn><sortState ref=\"A2:A2\"><sortCondition ref=\"A2:A2\" customList=\"{X},other\"/></sortState></autoFilter>");
        var (report, _, text) = Cells(input, ("Sheet1", "A2"));
        Gone(report, text);
    }

    [Theory]
    [InlineData("<worksheetSource name=\"T1\"/>")]
    [InlineData("<worksheetSource name=\"src\"/>")]
    [InlineData("<worksheetSource ref=\"A1:A2\" sheet=\"Sheet1\"/>")]
    [InlineData("<worksheetSource name=\"nowhere\"/>")]
    public void APivotCacheOverRemovedCellsIsNotVerified(string source)
    {
        byte[] input = Book(
            "<row r=\"1\">" + Str("A1", "h") + "</row><row r=\"2\">" + Str("A2", X) + "</row>",
            "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>",
            b => b.Add("/xl/tables/table1.xml", Sml + "table+xml", $"<table xmlns=\"{S}\" id=\"1\" name=\"T1\" displayName=\"T1\" ref=\"A1:A2\"><tableColumns count=\"1\"><tableColumn id=\"1\" name=\"h\"/></tableColumns></table>")
                .Rel("/xl/worksheets/sheet1.xml", "rId1", "table", "../tables/table1.xml")
                .Add("/xl/pivotCache/pivotCacheDefinition1.xml", Sml + "pivotCacheDefinition+xml", $"<pivotCacheDefinition xmlns=\"{S}\"><cacheSource type=\"worksheet\">{source}</cacheSource><cacheFields count=\"1\"><cacheField name=\"h\" numFmtId=\"0\"><sharedItems count=\"1\"><s v=\"{X}\"/></sharedItems></cacheField></cacheFields></pivotCacheDefinition>")
                .Rel("/xl/workbook.xml", "rId7", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml"),
            names: "<definedName name=\"src\">Sheet1!$A$1:$A$2</definedName>");
        var (report, _, _) = Cells(input, ("Sheet1", "A2"));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.pivot-cache-source");
    }

    private static Action<PackageBuilder> Chart(string contentType, string relationship, string xml) => b => b
        .Add("/xl/drawings/drawing1.xml", Dml.Replace("drawingml.", "drawing+xml", StringComparison.Ordinal), $"<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"{A}\"/>")
        .Rel("/xl/worksheets/sheet1.xml", "rId1", "drawing", "../drawings/drawing1.xml")
        .Add("/xl/charts/chart1.xml", contentType, xml)
        .Rel("/xl/drawings/drawing1.xml", "rId2", relationship, "../charts/chart1.xml");

    private static string Series(string body) =>
        $"<c:chartSpace xmlns:c=\"{C}\" xmlns:a=\"{A}\" xmlns:c15=\"http://schemas.microsoft.com/office/drawing/2012/chart\"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>{body}</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>";

    private static string Category(string formula) =>
        $"<c:cat><c:strRef><c:f>{formula}</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{X}</c:v></c:pt></c:strCache></c:strRef></c:cat>";

    [Theory]
    [InlineData("Sheet1!$A$1")]
    [InlineData("Names")]
    [InlineData("[0]!Names")]
    [InlineData("(Sheet1!$C$1,Sheet1!$A$1)")]
    [InlineData("Dynamic")]
    [InlineData("Undefined")]
    public void ChartCachesGoWhateverTheReferenceIsCalled(string formula)
    {
        byte[] input = Book(
            "<row r=\"1\">" + Str("A1", X) + Str("C1", "c") + "</row>",
            "<drawing r:id=\"rId1\"/>",
            Chart(Dml + "chart+xml", "chart", Series(Category(formula))),
            names: "<definedName name=\"Names\">Sheet1!$A$1</definedName><definedName name=\"Dynamic\">OFFSET(Sheet1!$C$1,0,-2)</definedName>");
        var (report, _, text) = Cells(input, ("Sheet1", "A1"));
        Gone(report, text);
    }

    [Fact]
    public void CellRangeLabelCachesAndChartexLevelsGo()
    {
        string labels = $"<c:extLst><c:ext uri=\"x\"><c15:datalabelsRange><c15:f>Sheet1!$A$1</c15:f><c15:dlblRangeCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{X}</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>";
        byte[] classic = Book("<row r=\"1\">" + Str("A1", X) + "</row>", "<drawing r:id=\"rId1\"/>", Chart(Dml + "chart+xml", "chart", Series(labels)));
        var (report, _, text) = Cells(classic, ("Sheet1", "A1"));
        Gone(report, text);

        string chartex = $"<cx:chartSpace xmlns:cx=\"{Cx}\"><cx:chartData><cx:data id=\"0\"><cx:strDim type=\"cat\"><cx:f>Sheet1!$A$1</cx:f><cx:lvl ptCount=\"1\" name=\"{X}\"><cx:pt idx=\"0\">{X}</cx:pt></cx:lvl></cx:strDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId=\"funnel\"><cx:tx><cx:txData><cx:f>Sheet1!$A$1</cx:f><cx:v>{X}</cx:v></cx:txData></cx:tx><cx:dataId val=\"0\"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>";
        byte[] modern = Book("<row r=\"1\">" + Str("A1", X) + "</row>", "<drawing r:id=\"rId1\"/>", Chart("application/vnd.ms-office.chartex+xml", "http://schemas.microsoft.com/office/2014/relationships/chartEx", chartex));
        (report, _, text) = Cells(modern, ("Sheet1", "A1"));
        Gone(report, text);
    }

    [Fact]
    public void StoredResultsThatFollowFromRemovedCellsAreDropped()
    {
        string Result(string address, string formula, string value) => $"<c r=\"{address}\" t=\"str\"><f>{formula}</f><v>{value}</v></c>";
        byte[] input = Book(
            "<row r=\"1\">" + Str("A1", X) + Result("B1", "D1", X) + Result("C1", "UPPER(\"unrelated\")", "UNRELATED") + Result("D1", "A1", X) + Result("E1", "INDIRECT(\"A\"&amp;\"1\")", X) + Result("F1", "who", X) + "</row>"
            + "<row r=\"2\"><c r=\"A2\" t=\"str\"><f t=\"shared\" ref=\"A2:C2\" si=\"0\">A$1</f><v>QUOKKA4419</v></c><c r=\"C2\" t=\"str\"><f t=\"shared\" si=\"0\"/><v>n</v></c></row>",
            names: "<definedName name=\"who\">Sheet1!$A$1</definedName>",
            sheet2: "<row r=\"1\">" + Result("A1", "Sheet1!B1&amp;\"!\"", X + "!") + "</row>");
        var (report, _, text) = Cells(input, ("Sheet1", "A1"));
        Gone(report, text);
        Assert.Contains("<v>UNRELATED</v>", text, StringComparison.Ordinal);
        Assert.Contains("<v>n</v>", text, StringComparison.Ordinal); // its formula is C$1, which does not follow from a removed cell
        Assert.Contains("fullCalcOnLoad=\"1\"", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RulesAndScenarioValuesOfRemovedCellsGo()
    {
        byte[] input = Book(
            "<row r=\"1\">" + Str("A1", X) + Str("B1", "kept") + "</row>",
            $"<scenarios><scenario name=\"one\" count=\"1\"><inputCells r=\"A1\" val=\"{X}\"/></scenario></scenarios>"
            + $"<conditionalFormatting sqref=\"A1\"><cfRule type=\"containsText\" priority=\"1\" operator=\"containsText\" text=\"{X}\"><formula>NOT(ISERROR(SEARCH(\"{X}\",A1)))</formula></cfRule></conditionalFormatting>"
            + $"<dataValidations count=\"2\"><dataValidation type=\"list\" sqref=\"A1\"><formula1>\"{X},b\"</formula1></dataValidation><dataValidation type=\"list\" sqref=\"B1\"><formula1>\"yes,no\"</formula1></dataValidation></dataValidations>");
        var (report, _, text) = Cells(input, ("Sheet1", "A1"));
        Gone(report, text);
        Assert.Contains("<dataValidations count=\"1\">", text, StringComparison.Ordinal);
        Assert.DoesNotContain("<scenarios>", text, StringComparison.Ordinal);
    }

    [Fact]
    public void StoredExternalValuesAndRevisionHistoryGo()
    {
        byte[] input = Book(
            "<row r=\"1\"><c r=\"A1\" t=\"str\"><f>[1]Data!A1</f><v>QUOKKA4419</v></c></row>",
            extra: b => b.Add("/xl/externalLinks/externalLink1.xml", Sml + "externalLink+xml", $"<externalLink xmlns=\"{S}\"><externalBook xmlns:r=\"{R}\" r:id=\"rId1\"><sheetNames><sheetName val=\"Data\"/></sheetNames><sheetDataSet><sheetData sheetId=\"0\"><row r=\"1\"><cell r=\"A1\" t=\"str\"><v>{X}</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>")
                .Rel("/xl/workbook.xml", "rId5", "externalLink", "externalLinks/externalLink1.xml")
                .Rel("/xl/externalLinks/externalLink1.xml", "rId1", "externalLinkPath", "other.xlsx", external: true)
                .Add("/xl/revisions/revisionHeaders.xml", Sml + "revisionHeaders+xml", $"<headers xmlns=\"{S}\" guid=\"{{00000000-0000-0000-0000-000000000000}}\"/>")
                .Rel("/xl/workbook.xml", "rId6", "revisionHeaders", "revisions/revisionHeaders.xml")
                .Add("/xl/revisions/revisionLog1.xml", Sml + "revisionLog+xml", $"<revisions xmlns=\"{S}\"><rcc rId=\"1\" sId=\"1\"><nc r=\"A1\" t=\"inlineStr\"><is><t>{X}</t></is></nc></rcc></revisions>")
                .Rel("/xl/revisions/revisionHeaders.xml", "rId1", "revisionLog", "revisionLog1.xml"),
            workbookAfter: "<externalReferences><externalReference r:id=\"rId5\"/></externalReferences>");
        var (report, _, text) = Cells(input, ("Sheet1", "A1"));
        Gone(report, text);
        Assert.DoesNotContain("revisionLog", text, StringComparison.Ordinal);
    }

    [Fact]
    public void TextLinkedToARemovedCellGoesFromTheShape()
    {
        string drawing = $"<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"{A}\"><xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"1\" cy=\"1\"/><xdr:sp textlink=\"$A$1\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"t\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:fld id=\"{{11111111-1111-1111-1111-111111111111}}\" type=\"TxLink\"><a:t>{X}</a:t></a:fld></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>";
        byte[] input = Book("<row r=\"1\">" + Str("A1", X) + "</row>", "<drawing r:id=\"rId1\"/>",
            b => b.Add("/xl/drawings/drawing1.xml", "application/vnd.openxmlformats-officedocument.drawing+xml", drawing).Rel("/xl/worksheets/sheet1.xml", "rId1", "drawing", "../drawings/drawing1.xml"));
        var (report, _, text) = Cells(input, ("Sheet1", "A1"));
        Gone(report, text);
    }

    [Theory]
    [InlineData("$A$1:$B$1", false)]
    [InlineData("$C$1:$D$1", true)]
    public void ACameraPictureOfRemovedCellsIsNotVerified(string shown, bool verified)
    {
        string drawing = $"<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"{A}\" xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"1\" cy=\"1\"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"c\"><a:extLst><a:ext uri=\"x\"><a14:cameraTool cellRange=\"{shown}\" spid=\"_x0000_s1025\"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill/><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>";
        byte[] input = Book("<row r=\"1\">" + Str("A1", X) + "</row>", "<drawing r:id=\"rId1\"/>",
            b => b.Add("/xl/drawings/drawing1.xml", "application/vnd.openxmlformats-officedocument.drawing+xml", drawing).Rel("/xl/worksheets/sheet1.xml", "rId1", "drawing", "../drawings/drawing1.xml"));
        var (report, _, _) = Cells(input, ("Sheet1", "A1"));
        Assert.Equal(verified, report.Verified);
    }

    [Theory]
    [InlineData("A1")] // the formula is removed and its values stay outside
    [InlineData("A2")] // the formula stays and writes the value back
    public void AnArrayFormulaCutByTheRegionIsNotVerified(string range)
    {
        byte[] input = Book("<row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1:A2\">C1:C2</f><v>1</v></c></row><row r=\"2\"><c r=\"A2\"><v>2</v></c></row>");
        var (report, _, _) = Cells(input, ("Sheet1", range));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.shared-formula-extent");
    }

    // ---- diagrams, shared by presentations and documents

    private static void Diagram(PackageBuilder b, string owner, string folder, string first)
    {
        b.Add($"/{folder}/diagrams/data1.xml", Dml + "diagramData+xml", $"<dgm:dataModel xmlns:dgm=\"{Dgm}\" xmlns:a=\"{A}\"><dgm:ptLst><dgm:pt modelId=\"1\"><dgm:t><a:bodyPr/><a:p><a:r><a:t>{X}</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:extLst><a:ext uri=\"{Dsp}\"><dsp:dataModelExt xmlns:dsp=\"{Dsp}\" relId=\"rId6\" minVer=\"{Dgm}\"/></a:ext></dgm:extLst></dgm:dataModel>")
            .Add($"/{folder}/diagrams/drawing1.xml", "application/vnd.ms-office.drawingml.diagramDrawing+xml", $"<dsp:drawing xmlns:dsp=\"{Dsp}\" xmlns:a=\"{A}\"><dsp:spTree><dsp:sp modelId=\"1\"><dsp:txBody><a:bodyPr/><a:p><a:r><a:t>{X}</a:t></a:r></a:p></dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>")
            .Add($"/{folder}/diagrams/layout1.xml", Dml + "diagramLayout+xml", $"<dgm:layoutDef xmlns:dgm=\"{Dgm}\"><dgm:layoutNode/></dgm:layoutDef>")
            .Rel(owner, first, "diagramData", "../diagrams/data1.xml".Substring(folder == "word" ? 3 : 0))
            .Rel(owner, "rId3", "diagramLayout", "../diagrams/layout1.xml".Substring(folder == "word" ? 3 : 0))
            .Rel(owner, "rId6", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", "../diagrams/drawing1.xml".Substring(folder == "word" ? 3 : 0));
    }

    private static string RelIds => $"<dgm:relIds xmlns:dgm=\"{Dgm}\" r:dm=\"rId2\" r:lo=\"rId3\"/>";

    // ---- presentations

    private static string Shape(int id, string name, string text, string placeholder = "") =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"{name}\"/><p:cNvSpPr/><p:nvPr>{placeholder}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>";

    private static string Slide(string shapes) =>
        $"<p:sld xmlns:p=\"{P}\" xmlns:a=\"{A}\" xmlns:r=\"{R}\"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>";

    private static byte[] Deck(string slide1, string slide2, Action<PackageBuilder>? extra = null)
    {
        var b = new PackageBuilder();
        b.Add("/ppt/presentation.xml", Pml + "presentation.main+xml", $"<p:presentation xmlns:p=\"{P}\" xmlns:r=\"{R}\"><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId1\"/><p:sldId id=\"257\" r:id=\"rId2\"/></p:sldIdLst><p:sldSz cx=\"9144000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>")
            .Add("/ppt/slides/slide1.xml", Pml + "slide+xml", Slide(slide1))
            .Add("/ppt/slides/slide2.xml", Pml + "slide+xml", Slide(slide2))
            .Rel(null, "rId1", "officeDocument", "ppt/presentation.xml")
            .Rel("/ppt/presentation.xml", "rId1", "slide", "slides/slide1.xml")
            .Rel("/ppt/presentation.xml", "rId2", "slide", "slides/slide2.xml");
        extra?.Invoke(b);
        return b.Build();
    }

    private static (RedactionReport Report, string Text) Slides(byte[] input, RedactionRegion region)
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(region);
        using Presentation deck = Presentation.Open(new MemoryStream(input));
        using var output = new MemoryStream();
        RedactionReport report = deck.Redact(plan, output);
        using (Presentation.Open(new MemoryStream(output.ToArray())))
        {
        }

        return (report, All(output.ToArray()));
    }

    [Fact]
    public void ASmartArtShapeTakesItsStoredDrawing()
    {
        string frame = $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"10\" name=\"Diagram\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1\" cy=\"1\"/></p:xfrm><a:graphic><a:graphicData uri=\"{Dgm}\">{RelIds}</a:graphicData></a:graphic></p:graphicFrame>";
        var (report, text) = Slides(Deck(frame, string.Empty, b => Diagram(b, "/ppt/slides/slide1.xml", "ppt", "rId2")), new ShapeRegion(1, "Diagram"));
        Gone(report, text);
    }

    [Fact]
    public void ATitleGoesFromThePropertiesAndTheHistory()
    {
        byte[] input = Deck(Shape(2, "Secret", X, "<p:ph type=\"title\"/>"), string.Empty, b => b
            .Add("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml", $"<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><TitlesOfParts><vt:vector size=\"1\" baseType=\"lpstr\"><vt:lpstr>{X}</vt:lpstr></vt:vector></TitlesOfParts></Properties>")
            .Add("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml", $"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>{X}</dc:title></cp:coreProperties>")
            .Rel(null, "rId2", "extended-properties", "docProps/app.xml")
            .Rel(null, "rId3", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml")
            .Add("/ppt/changesInfos/changesInfo1.xml", "application/vnd.ms-powerpoint.changesinfo+xml", $"<pc:chgInfo xmlns:pc=\"http://schemas.microsoft.com/office/powerpoint/2013/main/command\" xmlns:a=\"{A}\"><a:t>{X}</a:t></pc:chgInfo>")
            .Rel("/ppt/presentation.xml", "rId9", "http://schemas.microsoft.com/office/2016/11/relationships/changesInfo", "changesInfos/changesInfo1.xml"));
        var (report, text) = Slides(input, new ShapeRegion(1, "Secret"));
        Gone(report, text);
    }

    private static string Zoom =>
        "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:pslz=\"http://schemas.microsoft.com/office/powerpoint/2016/slidezoom\" Requires=\"pslz\">"
        + $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"7\" name=\"Slide Zoom\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1\" cy=\"1\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/powerpoint/2016/slidezoom\"><pslz:sldZm><pslz:sldZmObj sldId=\"257\" cId=\"0\"><pslz:zmPr id=\"{{11111111-1111-1111-1111-111111111111}}\"><a:blip r:embed=\"rId8\"/></pslz:zmPr></pslz:sldZmObj></pslz:sldZm></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>"
        + "<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id=\"7\" name=\"Slide Zoom\"><a:hlinkClick r:id=\"rId7\" action=\"ppaction://hlinksldjump\"/></p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"rId8\"/></p:blipFill><p:spPr/></p:pic></mc:Fallback></mc:AlternateContent>";

    private static byte[] ZoomDeck() => Deck(Zoom + Shape(2, "Kept", "kept"), Shape(2, "Secret", X) + Shape(3, "Other", "other"), b => b
        .AddBytes("/ppt/media/image1.png", "image/png", [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, .. "PREVIEWOFSLIDETWO"u8])
        .Rel("/ppt/slides/slide1.xml", "rId7", "slide", "slide2.xml")
        .Rel("/ppt/slides/slide1.xml", "rId8", "image", "../media/image1.png"));

    [Fact]
    public void AZoomOfARemovedSlideGoesWithItsPreview()
    {
        var (report, text) = Slides(ZoomDeck(), new SlideRegion(2));
        Gone(report, text);
        Assert.DoesNotContain("PREVIEWOFSLIDETWO", text, StringComparison.Ordinal);
        Assert.DoesNotContain("sldZm", text, StringComparison.Ordinal);
        Assert.Contains("kept", text, StringComparison.Ordinal);
    }

    [Fact]
    public void AZoomOfASlideThatLostAShapeGoesToo()
    {
        var (report, text) = Slides(ZoomDeck(), new ShapeRegion(2, "Secret"));
        Gone(report, text);
        Assert.DoesNotContain("PREVIEWOFSLIDETWO", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ACommentOnARemovedShapeGoes()
    {
        byte[] input = Deck(Shape(2, "Secret", X), string.Empty, b => b
            .Add("/ppt/comments/modernComment_1.xml", "application/vnd.ms-powerpoint.comments+xml", $"<p188:cmLst xmlns:p188=\"http://schemas.microsoft.com/office/powerpoint/2018/8/main\" xmlns:ac=\"http://schemas.microsoft.com/office/drawing/2013/main/command\" xmlns:a=\"{A}\"><p188:cm id=\"{{1}}\" authorId=\"{{2}}\"><ac:deMkLst><ac:spMk id=\"2\"/></ac:deMkLst><p188:txBody><a:bodyPr/><a:p><a:r><a:t>about {X}</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>")
            .Rel("/ppt/slides/slide1.xml", "rId4", "http://schemas.microsoft.com/office/2018/10/relationships/comments", "../comments/modernComment_1.xml"));
        var (report, text) = Slides(input, new ShapeRegion(1, "Secret"));
        Gone(report, text);
    }

    // ---- documents

    private static string Para(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    private static byte[] Doc(string body, Action<PackageBuilder>? extra = null)
    {
        var b = new PackageBuilder();
        b.Add("/word/document.xml", Wml + "document.main+xml", $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{R}\"><w:body>{body}<w:sectPr/></w:body></w:document>")
            .Rel(null, "rId1", "officeDocument", "word/document.xml");
        extra?.Invoke(b);
        return b.Build();
    }

    private static (RedactionReport Report, string Text, string Body) Paragraphs(byte[] input, int first, int last)
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(new ParagraphRegion(first, last));
        using Document doc = Document.Open(new MemoryStream(input));
        using var output = new MemoryStream();
        RedactionReport report = doc.Redact(plan, output);
        using (Document.Open(new MemoryStream(output.ToArray())))
        {
        }

        string all = All(output.ToArray());
        int at = all.IndexOf("<w:body>", StringComparison.Ordinal);
        return (report, all, all[at..all.IndexOf("</w:body>", StringComparison.Ordinal)]);
    }

    private static int Times(string text, string part) => text.Split(part).Length - 1;

    [Fact]
    public void ASmartArtParagraphTakesItsStoredDrawing()
    {
        string inline = $"<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"1\" cy=\"1\"/><wp:docPr id=\"1\" name=\"Diagram\"/><a:graphic xmlns:a=\"{A}\"><a:graphicData uri=\"{Dgm}\">{RelIds}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";
        var (report, text, _) = Paragraphs(Doc(inline + Para("kept"), b => Diagram(b, "/word/document.xml", "word", "rId2")), 0, 0);
        Gone(report, text);
    }

    private static string Char(string type) => $"<w:r><w:fldChar w:fldCharType=\"{type}\"/></w:r>";

    [Theory]
    [InlineData(0, 0)] // the begin and the instruction
    [InlineData(2, 2)] // the end
    [InlineData(1, 1)] // a line of the result
    public void AFieldCutByTheRegionIsUnlinked(int first, int last)
    {
        string body = "<w:p>" + Char("begin") + "<w:r><w:instrText> TOC \\o \"QUOKKA4419\" </w:instrText></w:r>" + Char("separate") + "<w:r><w:t>one</w:t></w:r></w:p>"
            + Para("two") + "<w:p><w:r><w:t>three</w:t></w:r>" + Char("end") + "</w:p>";
        var (report, _, output) = Paragraphs(Doc(body), first, last);
        Assert.True(report.Verified);
        Assert.DoesNotContain("fldChar", output, StringComparison.Ordinal);
        Assert.DoesNotContain("instrText", output, StringComparison.Ordinal);
        Assert.DoesNotContain(">" + (first == 0 ? "one" : first == 1 ? "two" : "three") + "<", output, StringComparison.Ordinal);
    }

    [Fact]
    public void RangesThatCrossTheRegionKeepBothEnds()
    {
        string body = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"b\"/><w:r><w:t>QUOKKA4419</w:t></w:r><w:commentRangeStart w:id=\"3\"/><w:permStart w:id=\"4\" w:edGrp=\"everyone\"/></w:p>"
            + "<w:p><w:r><w:t>kept</w:t></w:r><w:bookmarkEnd w:id=\"1\"/><w:commentRangeEnd w:id=\"3\"/><w:permEnd w:id=\"4\"/></w:p>"
            + "<w:p><w:ins w:id=\"9\" w:author=\"a\"><w:bookmarkStart w:id=\"2\" w:name=\"c\"/><w:r><w:t>QUOKKA4419</w:t></w:r></w:ins></w:p><w:bookmarkEnd w:id=\"2\"/>";
        var (report, text, output) = Paragraphs(Doc(body), 0, 0);
        Assert.Equal((2, 2, 1, 1), (Times(output, "<w:bookmarkStart "), Times(output, "<w:bookmarkEnd "), Times(output, "<w:commentRangeStart "), Times(output, "<w:permStart ")));
        (report, _, output) = Paragraphs(Doc(body), 2, 2);
        Assert.Contains("<w:bookmarkStart w:id=\"2\" w:name=\"c\"/>", output, StringComparison.Ordinal);
    }

    private const string Store = "{11111111-1111-1111-1111-111111111111}";

    private static Action<PackageBuilder> CustomXml => b => b
        .Add("/customXml/item1.xml", "application/xml", "<r xmlns=\"urn:x\"><v>AB12</v><keep>other</keep></r>")
        .Add("/customXml/itemProps1.xml", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml", $"<ds:datastoreItem ds:itemID=\"{Store}\" xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"/>")
        .Rel("/word/document.xml", "rId8", "customXml", "../customXml/item1.xml")
        .Rel("/customXml/item1.xml", "rId1", "customXmlProps", "itemProps1.xml");

    private static string Bound(string xpath) => $"<w:dataBinding w:prefixMappings=\"xmlns:ns0='urn:x'\" w:xpath=\"{xpath}\" w:storeItemID=\"{Store}\"/>";

    [Fact]
    public void BoundDataIsEmptied()
    {
        string sdt = "<w:p><w:sdt><w:sdtPr>" + Bound("/ns0:r[1]/ns0:v[1]") + "<w:text/></w:sdtPr><w:sdtContent><w:r><w:t>AB12</w:t></w:r></w:sdtContent></w:sdt></w:p>";
        string other = "<w:sdt><w:sdtPr>" + Bound("/ns0:r[1]/ns0:v[1]") + "<w:text/></w:sdtPr><w:sdtContent>" + Para("AB12") + "</w:sdtContent></w:sdt>";
        var (report, text, _) = Paragraphs(Doc(sdt + other, CustomXml), 0, 0);
        Gone(report, text, "AB12");
        Assert.Contains("<keep>other</keep>", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ABindingThatCannotBeFollowedIsNotVerified()
    {
        string sdt = "<w:sdt><w:sdtPr>" + Bound("//ns0:v") + "</w:sdtPr><w:sdtContent>" + Para("AB12") + "</w:sdtContent></w:sdt>";
        var (report, _, _) = Paragraphs(Doc(sdt, CustomXml), 0, 0);
        Assert.False(report.Verified);
    }

    [Fact]
    public void AControlAroundTheRegionLosesWhatItSaysAboutIt()
    {
        string sdt = $"<w:sdt><w:sdtPr><w:alias w:val=\"{X}\"/><w:tag w:val=\"{X}\"/><w:placeholder><w:docPart w:val=\"Mine\"/></w:placeholder><w:dropDownList w:lastValue=\"{X}\"><w:listItem w:displayText=\"{X}\" w:value=\"{X}\"/></w:dropDownList></w:sdtPr><w:sdtContent>{Para(X)}</w:sdtContent></w:sdt>";
        byte[] input = Doc(sdt + Para("kept"), b => b
            .Add("/word/glossary/document.xml", Wml + "document.glossary+xml", $"<w:glossaryDocument xmlns:w=\"{W}\"><w:docParts><w:docPart><w:docPartPr><w:name w:val=\"Mine\"/></w:docPartPr><w:docPartBody>{Para("type " + X)}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>")
            .Rel("/word/document.xml", "rId4", "glossaryDocument", "glossary/document.xml"));
        var (report, text, _) = Paragraphs(input, 0, 0);
        Gone(report, text);
    }

    [Fact]
    public void TableCaptionsHeadingRepeatsAndTitlesGo()
    {
        string body = $"<w:tbl><w:tblPr><w:tblCaption w:val=\"{X}\"/><w:tblDescription w:val=\"{X}\"/></w:tblPr><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{Para(X)}</w:tc></w:tr></w:tbl>{Para("kept")}";
        byte[] input = Doc(body, b => b
            .Add("/word/header1.xml", Wml + "header+xml", $"<w:hdr xmlns:w=\"{W}\"><w:p>{Char("begin")}<w:r><w:instrText> STYLEREF 1 </w:instrText></w:r>{Char("separate")}<w:r><w:t>{X}</w:t></w:r>{Char("end")}</w:p></w:hdr>")
            .Rel("/word/document.xml", "rId4", "header", "header1.xml")
            .Add("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml", $"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>{X}</dc:title></cp:coreProperties>")
            .Rel(null, "rId3", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"));
        var (report, text, _) = Paragraphs(input, 0, 0);
        Gone(report, text);
    }

    [Fact]
    public void TheOtherCopiesOfATextBoxAndAMoveGo()
    {
        string box = $"<w:txbxContent>{Para(X)}</w:txbxContent>";
        string twin = "<w:p><w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><mc:Choice Requires=\"w\"><w:pict>" + box + "</w:pict></mc:Choice><mc:Fallback><w:pict>" + box + "</w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>";
        var (report, text, _) = Paragraphs(Doc(twin), 1, 1);
        Gone(report, text);

        string Move(string kind, string id, string textElement) => $"<w:p><w:{kind}RangeStart w:id=\"{id}\" w:name=\"m\"/><w:{kind} w:id=\"{id}0\" w:author=\"a\"><w:r><w:{textElement}>{X}</w:{textElement}></w:r></w:{kind}><w:{kind}RangeEnd w:id=\"{id}\"/></w:p>";
        (report, text, _) = Paragraphs(Doc(Move("moveFrom", "1", "delText") + Para("kept") + Move("moveTo", "2", "t")), 2, 2);
        Gone(report, text);
    }

    [Fact]
    public void AParagraphHoldingATextBoxIsRemovedWithItsParagraphs()
    {
        string outer = "<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape><v:textbox><w:txbxContent>" + Para(X) + Para(X) + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";
        var (report, text, _) = Paragraphs(Doc(outer + Para("kept")), 0, 0);
        Gone(report, text);
    }

    [Fact]
    public void AnEmptyParagraphRegionIsNotVerified()
    {
        var (report, _, _) = Paragraphs(Doc("<w:p/>" + Para(X)), 0, 0);
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-failed");
    }
}
