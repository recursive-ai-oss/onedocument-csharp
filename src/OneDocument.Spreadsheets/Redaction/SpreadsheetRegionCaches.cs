using System.Globalization;
using System.Linq;
using System.Text;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.TextExtraction;

namespace RecursiveAI.OneDocument.Spreadsheets;

// What the rest of the workbook stores of the cells a region takes away.
internal static partial class SpreadsheetRegions
{
    private static void Drawing(Operation op, SheetState sheet, string part)
    {
        MarkupDocument? doc = RedactionSupport.Load(op.Package, part, op.Limits);
        if (doc is null || doc.Root.IsNull)
        {
            op.Report.Unchecked("redaction.region-failed", part, "A drawing of the sheet could not be read.");
            return;
        }

        var known = new HashSet<string>(op.Package.GetRelationships(part).Select(static r => r.Id), StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.Ordinal);
        var diagramDrawings = new HashSet<string>(StringComparer.Ordinal);
        bool diagrams = false;
        int n = 0;
        foreach (MarkupNode anchor in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString is "twoCellAnchor" or "oneCellAnchor").ToList())
        {
            MarkupNode from = RedactionSupport.ChildrenNamed(anchor, "from").FirstOrDefault();
            if (from.IsNull)
            {
                continue;
            }

            string? col = RedactionSupport.ChildrenNamed(from, "col").Select(static e => e.InnerText).FirstOrDefault();
            string? row = RedactionSupport.ChildrenNamed(from, "row").Select(static e => e.InnerText).FirstOrDefault();
            if (int.TryParse(row, out int r) && int.TryParse(col, out int c) && sheet.In(r + 1, c + 1))
            {
                used.UnionWith(RedactionSupport.RelationshipIdsUsed(anchor, known));
                diagramDrawings.UnionWith(RegionRemoval.DiagramDrawings(op.Package, part, anchor, op.Limits, out bool diagram));
                diagrams |= diagram;
                anchor.Remove();
                Count(sheet, r + 1, c + 1);
                n++;
            }
        }

        RedactionSupport.DropUnusedRelationships(op.Package, part, doc, used);
        if (diagrams)
        {
            RegionRemoval.DropDiagramDrawings(op.Package, part, doc, diagramDrawings, op.Report, op.Limits);
        }

        RedactionSupport.Save(op.Package, part, doc);
        op.Report.Add("region-drawing", part, n);
    }

    // A chart that draws from a removed or derived cell keeps no cached values, labels or embedded copy of its data.
    private static void Charts(Operation op)
    {
        foreach (string part in op.Package.Parts.Where(static p => p.ContentType.Contains("drawingml.chart+xml", StringComparison.Ordinal) || p.ContentType.Contains("chartex+xml", StringComparison.Ordinal)).Select(static p => p.Name).ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(op.Package, part, op.Limits);
            if (doc is null || doc.Root.IsNull)
            {
                op.Report.Unchecked("redaction.region-failed", part, "A chart could not be read.");
                continue;
            }

            bool Touched(MarkupNode holder, params string[] names) => RedactionSupport.Descendants(holder)
                .Where(e => names.Contains(e.LocalNameString, StringComparer.Ordinal))
                .Any(e => op.References.Touches(e.InnerText, -1));

            int n = 0;
            void Drop(IEnumerable<MarkupNode> nodes)
            {
                foreach (MarkupNode node in nodes.ToList())
                {
                    node.Remove();
                    n++;
                }
            }

            var series = new HashSet<MarkupNode>();
            foreach (MarkupNode e in RedactionSupport.Descendants(doc.Root).ToList())
            {
                switch (e.LocalNameString)
                {
                    case "strRef" or "numRef" or "multiLvlStrRef" when Touched(e, "f", "sqref"):
                        Drop(e.ChildElements.Where(static c => c.LocalNameString is "strCache" or "numCache" or "multiLvlStrCache"));
                        AddSeries(e, series);
                        break;
                    case "datalabelsRange" when Touched(e, "f", "sqref"):
                        Drop(e.ChildElements.Where(static c => c.LocalNameString == "dlblRangeCache"));
                        AddSeries(e, series);
                        break;

                    // [MS-ODRAWXML] chartex: a dimension's levels and a text's value are caches of the formula beside them.
                    case "strDim" or "numDim" when Touched(e, "f", "nf"):
                        Drop(e.ChildElements.Where(static c => c.LocalNameString == "lvl"));
                        break;
                    case "txData" when Touched(e, "f"):
                        Drop(e.ChildElements.Where(static c => c.LocalNameString == "v"));
                        break;
                }
            }

            // Data labels of such a series keep the text their fields showed.
            foreach (MarkupNode ser in series)
            {
                Drop(RedactionSupport.Descendants(ser).Where(static e => e.LocalNameString is "dlblFieldTableCache" or "dlblRangeCache"));
                foreach (MarkupNode t in RedactionSupport.Descendants(ser).Where(static e => e.LocalNameString == "t" && e.Parent.LocalNameString == "fld").ToList())
                {
                    t.SetText(string.Empty);
                    n++;
                }
            }

            if (n == 0)
            {
                continue;
            }

            var used = new HashSet<string>(StringComparer.Ordinal);
            var known = new HashSet<string>(op.Package.GetRelationships(part).Select(static r => r.Id), StringComparer.Ordinal);
            foreach (MarkupNode ext in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "externalData").ToList())
            {
                used.UnionWith(RedactionSupport.RelationshipIdsUsed(ext, known));
                ext.Remove();
            }

            RedactionSupport.DropUnusedRelationships(op.Package, part, doc, used);
            RedactionSupport.Save(op.Package, part, doc);
            op.Report.Add("region-chart-cache", part, n);
        }

        static void AddSeries(MarkupNode e, HashSet<MarkupNode> series)
        {
            for (MarkupNode p = e.Parent; !p.IsNull; p = p.Parent)
            {
                if (p.LocalNameString == "ser")
                {
                    series.Add(p);
                    return;
                }
            }
        }
    }

    // A shape whose text is linked to a cell keeps a copy of what the cell showed.
    private static void LinkedText(Operation op)
    {
        var owners = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (SheetState sheet in op.Sheets)
        {
            foreach (string drawing in RedactionSupport.RelatedParts(op.Package, sheet.Part, "/drawing"))
            {
                owners[drawing] = sheet.Index;
            }
        }

        foreach (string part in op.Package.Parts.Where(static p => p.ContentType.Contains("drawing+xml", StringComparison.Ordinal) || p.ContentType.Contains("chartshapes+xml", StringComparison.Ordinal)).Select(static p => p.Name).ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(op.Package, part, op.Limits);
            if (doc is null || doc.Root.IsNull)
            {
                continue;
            }

            int n = 0;
            foreach (MarkupNode shape in RedactionSupport.Descendants(doc.Root).Where(static e => !string.IsNullOrEmpty(e.GetAttribute("textlink"))).ToList())
            {
                if (!op.References.Touches(shape.GetAttribute("textlink")!, owners.GetValueOrDefault(part, -1)))
                {
                    continue;
                }

                foreach (MarkupNode t in RedactionSupport.Descendants(shape).Where(static e => e.LocalNameString == "t").ToList())
                {
                    t.SetText(string.Empty);
                    n++;
                }
            }

            RedactionSupport.Save(op.Package, part, doc);
            op.Report.Add("region-linked-text", part, n);
        }
    }

    // A camera picture is a drawing of a cell range. It cannot be redrawn here and no search reads it, so one that shows removed cells
    // leaves the output unverified. [MS-ODRAWXML] a14:cameraTool; ECMA-376 Part 4 x:FmlaPict in the legacy drawing.
    private static void CameraPictures(Operation op)
    {
        foreach (SheetState sheet in op.Sheets)
        {
            foreach (string part in RedactionSupport.RelatedParts(op.Package, sheet.Part, "/drawing").Concat(RedactionSupport.RelatedParts(op.Package, sheet.Part, "/vmlDrawing")).ToList())
            {
                if (RedactionSupport.Load(op.Package, part, op.Limits) is not { Root.IsNull: false } doc)
                {
                    continue;
                }

                foreach (MarkupNode e in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString is "cameraTool" or "FmlaPict"))
                {
                    string range = e.LocalNameString == "cameraTool" ? e.GetAttribute("cellRange") ?? string.Empty : e.InnerText;
                    if (op.References.Touches(range, sheet.Index))
                    {
                        op.Report.Unchecked("redaction.unchecked", part, "A picture shows cells the region takes away as they were; delete the picture first.");
                    }
                }
            }
        }
    }

    // A pivot cache holds the values of its source, and a pivot table's cells show them. Neither can be cut down without rebuilding the
    // pivot table, so both make the output unverified.
    private static void Pivots(Operation op)
    {
        foreach (string part in op.Package.Parts.Where(static p => p.ContentType.Contains("pivotCacheDefinition+xml", StringComparison.Ordinal)).Select(static p => p.Name).ToList())
        {
            MarkupDocument? doc = RedactionSupport.Load(op.Package, part, op.Limits);
            if (doc is null || doc.Root.IsNull)
            {
                op.Report.Unchecked("redaction.pivot-cache-source", part, "A pivot cache could not be read.");
                continue;
            }

            foreach (MarkupNode source in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString is "worksheetSource" or "rangeSet").ToList())
            {
                if (RelId(source) is not null)
                {
                    continue; // another workbook
                }

                string? name = source.GetAttribute("name");
                string? sheet = source.GetAttribute("sheet");
                var areas = new List<SheetArea>();
                bool known;
                if (name is not null)
                {
                    // A table or a defined name; a table may be called like a cell, so the name is looked up and not parsed.
                    int scope = sheet is null ? -1 : op.References.SheetIndex(sheet);
                    known = false;
                    if (op.References.Tables.TryGetValue(name, out RegionTable? table))
                    {
                        areas.Add(new SheetArea(table.Sheet, table.Row1, table.Column1, table.Row2, table.Column2));
                        known = true;
                    }
                    else if (op.References.Names.TryGetValue((scope, name.ToUpperInvariant()), out string? text) || op.References.Names.TryGetValue((-1, name.ToUpperInvariant()), out text))
                    {
                        known = op.References.TryResolve(text, scope, areas);
                    }
                }
                else
                {
                    known = CellRangeRegion.TryParse((source.GetAttribute("ref") ?? string.Empty).Replace("$", string.Empty, StringComparison.Ordinal), out int r1, out int c1, out int r2, out int c2)
                        && sheet is not null && op.References.SheetIndex(sheet) >= 0;
                    if (known)
                    {
                        areas.Add(new SheetArea(op.References.SheetIndex(sheet!), r1, c1, r2, c2));
                    }
                }

                if (!known || areas.Count == 0 || areas.Exists(op.References.Dirty))
                {
                    op.Report.Gap("redaction.pivot-cache-source", part, "A pivot cache is built from cells the region takes away (or from a source that cannot be told) and still holds their values; remove the pivot table first.");
                }
            }
        }

        foreach (SheetState sheet in op.Sheets.Where(static s => s.Regions.Count > 0))
        {
            foreach (string part in RedactionSupport.RelatedParts(op.Package, sheet.Part, "/pivotTable").ToList())
            {
                MarkupNode location = RedactionSupport.Load(op.Package, part, op.Limits) is { Root.IsNull: false } doc
                    ? RedactionSupport.ChildrenNamed(doc.Root, "location").FirstOrDefault() : default;
                if (location.IsNull || !CellRangeRegion.TryParse(location.GetAttribute("ref") ?? string.Empty, out int r1, out int c1, out int r2, out int c2)
                    || sheet.Regions.Exists(r => r.Area.Intersects(r1, c1, r2, c2)))
                {
                    op.Report.Gap("redaction.pivot-cache-source", part, "The region covers a pivot table, whose cache holds what it shows; remove the pivot table first.");
                }
            }
        }
    }

    // ECMA-376 Part 1: an external link stores the cells this workbook last read from the other one.
    private static void ExternalCaches(Operation op)
    {
        if (op.External.Count == 0)
        {
            return;
        }

        List<string?> links = RedactionSupport.Descendants(op.Workbook.Root).Where(static e => RedactionSupport.Is(e, NsKind.Sml, "externalReference"))
            .Select(e => RelId(e) is { } rid ? RedactionSupport.RelatedPart(op.Package, op.WorkbookPart, rid) : null).ToList();
        foreach (IGrouping<string, ExternalArea> book in op.External.GroupBy(static e => e.Workbook))
        {
            if (!int.TryParse(book.Key, NumberStyles.None, CultureInfo.InvariantCulture, out int number) || number < 1 || number > links.Count
                || links[number - 1] is not { } part || RedactionSupport.Load(op.Package, part, op.Limits) is not { } doc || doc.Root.IsNull)
            {
                op.Report.Unchecked("redaction.unchecked", "/", "A removed formula read another workbook, and the stored copy of those values could not be found.");
                continue;
            }

            List<string> sheets = RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "sheetName").Select(static e => e.GetAttribute("val") ?? string.Empty).ToList();
            int n = 0;
            foreach (MarkupNode data in RedactionSupport.Descendants(doc.Root).Where(static e => e.LocalNameString == "sheetData").ToList())
            {
                if (!int.TryParse(data.GetAttribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out int id) || id >= sheets.Count)
                {
                    continue;
                }

                List<ExternalArea> areas = book.Where(a => string.Equals(a.Sheet, sheets[id], StringComparison.OrdinalIgnoreCase)).ToList();
                foreach (MarkupNode cell in RedactionSupport.Descendants(data).Where(static e => e.LocalNameString == "cell").ToList())
                {
                    if (cell.GetAttribute("r") is { } address && CellRangeRegion.TryParseCell(address, out int row, out int col)
                        && areas.Exists(a => row >= a.Row1 && row <= a.Row2 && col >= a.Column1 && col <= a.Column2))
                    {
                        cell.Remove();
                        n++;
                    }
                }
            }

            RedactionSupport.Save(op.Package, part, doc);
            op.Report.Add("region-external-cache", part, n);
        }
    }

    // Stores that hold copies of cell values in forms that are not rewritten.
    private static void StoredElsewhere(Operation op)
    {
        foreach (string part in op.Package.Parts.Select(static p => p.Name).ToList())
        {
            if (part.StartsWith("/xl/model/", StringComparison.OrdinalIgnoreCase))
            {
                op.Report.Unchecked("redaction.unchecked", part, "The workbook has a data model, which may hold copies of the removed cells.");
            }
            else if (op.RichValues && part.StartsWith("/xl/richData/", StringComparison.OrdinalIgnoreCase))
            {
                op.Report.Unchecked("redaction.unchecked", part, "A removed cell held a rich value (a linked data type or a picture in the cell), which is stored here and was not removed.");
            }
        }
    }

    private static void Workbook(Operation op)
    {
        // The revision log of a shared workbook keeps old and new values of changed cells.
        var rels = op.Package.GetRelationships(op.WorkbookPart).ToList();
        int revisions = rels.RemoveAll(static r => r.Type.EndsWith("/revisionHeaders", StringComparison.Ordinal) || r.Type.EndsWith("/usernames", StringComparison.Ordinal));
        if (revisions > 0)
        {
            op.Package.SetRelationships(op.WorkbookPart, rels);
            op.Report.Add("region-history", op.WorkbookPart, revisions);
        }

        // A rename of a table column rewrote defined names.
        if (op.ResultsDropped)
        {
            CalculateOnLoad(op.Workbook.Root);
        }

        RedactionSupport.Save(op.Package, op.WorkbookPart, op.Workbook);
    }

    // ECMA-376 Part 1: calcPr/@fullCalcOnLoad. The position of calcPr in the workbook is fixed by the schema.
    private static void CalculateOnLoad(MarkupNode workbook)
    {
        MarkupNode calc = RedactionSupport.ChildrenNamed(workbook, "calcPr").FirstOrDefault();
        if (!calc.IsNull)
        {
            calc.SetAttribute("fullCalcOnLoad", "1");
            return;
        }

        byte[] xml = Encoding.UTF8.GetBytes($"<{RedactionSupport.Prefix(workbook)}calcPr fullCalcOnLoad=\"1\"/>");
        MarkupNode next = workbook.ChildElements.FirstOrDefault(static e => e.LocalNameString is "oleSize" or "customWorkbookViews" or "pivotCaches" or "smartTagPr" or "smartTagTypes" or "webPublishing" or "fileRecoveryPr" or "webPublishObjects" or "extLst");
        if (next.IsNull)
        {
            workbook.AppendXml(xml);
        }
        else
        {
            next.InsertXmlBefore(xml);
        }
    }
}
