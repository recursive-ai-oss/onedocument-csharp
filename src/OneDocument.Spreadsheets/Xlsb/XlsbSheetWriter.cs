using RecursiveAI.OneDocument.Packaging;
using System.Globalization;
using System.Linq;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Markup;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Xlsb;

/// <summary>Writes a worksheet part of SpreadsheetML markup as the records of a binary worksheet ([MS-XLSB] §2.1.7.62).</summary>
internal static class XlsbSheetWriter
{
    private static readonly string[] Panes = ["bottomRight", "topRight", "bottomLeft", "topLeft"];

    /// <summary>The plain text of each shared string among the parts, read when first asked for.</summary>
    public static Func<IReadOnlyList<string>> SharedStringTexts(IEnumerable<IPackagePart> parts, OpenContext context)
    {
        List<string>? texts = null;
        return () =>
        {
            if (texts is null)
            {
                IPackagePart? p = parts.FirstOrDefault(x => string.Equals(x.ContentType, XlsbBook.SharedStringsXmlType, StringComparison.OrdinalIgnoreCase));
                texts = p is null ? [] : [.. MarkupDocument.Parse(p.GetBytes(), context, p.Name).Root.Elements("si").Select(SheetWriter.StringItem)];
            }

            return texts;
        };
    }

    public static byte[] FromXml(ReadOnlyMemory<byte> xml, OpenContext context, string partName, XlsbFormulaContext cx, XlsbFontTable fonts, ILossSink loss, Func<IReadOnlyList<string>> sharedStrings)
    {
        MarkupDocument doc = MarkupDocument.Parse(xml, context, partName);
        using var ms = new MemoryStream();
        var w = new SheetWriter(ms, context, partName, cx, fonts, loss, doc.Root, sharedStrings);
        w.Run();
        return ms.ToArray();
    }

    private sealed record ArrayFormula(int R1, int R2, int C1, int C2, byte[] Rgce, byte[] Rgcb);

    private sealed class SheetWriter(Stream sink, OpenContext context, string partName, XlsbFormulaContext cx, XlsbFontTable fonts, ILossSink loss, MarkupNode root, Func<IReadOnlyList<string>> sharedStrings)
    {
        private readonly XlsbRecordWriter _w = new(sink);
        private readonly XlsbRecordData _d = new();
        // The array formulas written as such, by the cells they cover, and the style of the covered cell being written that the sheet does not hold.
        private readonly RangeCover<ArrayFormula> _arrays = new(context.Limits);
        private readonly List<(int First, int Last, int Style)> _columnStyles = [];
        private int _unheldStyle;
        private readonly Dictionary<int, (FormulaNode Node, int Row, int Column)> _shared = [];
        private double _defaultRowHeight = 15;
        private XlsbFeatureWriter? _featuresField;
        private XlsbFeatureWriter Features() => _featuresField ??= new XlsbFeatureWriter(_w, _d, context, partName, cx, loss);

        public void Run()
        {
            _w.Write(XlsbRecordType.BeginSheet);
            MarkupNode sheetPr = root.Element("sheetPr");
            WriteSheetPr(sheetPr);
            CoverArrays(root.Element("sheetData"));
            foreach (MarkupNode col in root.Element("cols").Elements("col"))
            {
                _columnStyles.Add((col.Int("min", 1) - 1, col.Int("max", col.Int("min", 1)) - 1, col.Int("style")));
            }

            _defaultRowHeight = root.Element("sheetFormatPr").Dbl("defaultRowHeight", 15);
            foreach (MarkupNode c in root.ChildElements)
            {
                if (c.TryRaw(out int t, out byte[] data))
                {
                    if (c.GetAttribute("d") is null)
                    {
                        _w.Write(t, data);
                    }

                    continue;
                }

                if (c.NamespaceUri != XlsbMarkup.MainNamespace)
                {
                    continue;
                }

                switch (c.LocalNameString)
                {
                    case "sheetPr":
                        break;
                    case "dimension":
                        if (XlsbAddress.TryParseRange(c.Str("ref"), out int a, out int b, out int cc1, out int cc2))
                        {
                            // The used range includes every cell an array covers.
                            foreach (int row in _arrays.Rows)
                            {
                                a = Math.Min(a, row);
                                b = Math.Max(b, row);
                                foreach (int column in _arrays.Columns(row, []))
                                {
                                    cc1 = Math.Min(cc1, column);
                                    cc2 = Math.Max(cc2, column);
                                }
                            }

                            _d.I32(a);
                            _d.I32(b);
                            _d.I32(cc1);
                            _d.I32(cc2);
                            _w.Write(XlsbRecordType.WsDim, _d);
                        }

                        break;
                    case "sheetViews":
                        WriteViews(c);
                        break;
                    case "sheetFormatPr":
                        WriteFormatPr(c);
                        break;
                    case "cols":
                        WriteCols(c);
                        break;
                    case "sheetData":
                        WriteSheetData(c);
                        break;
                    case "mergeCells":
                    {
                        var list = c.Elements("mergeCell").ToList();
                        if (list.Count > 0)
                        {
                            _d.U32((uint)list.Count);
                            _w.Write(XlsbRecordType.BeginMergeCells, _d);
                            foreach (MarkupNode m in list)
                            {
                                if (XlsbAddress.TryParseRange(m.Str("ref"), out int r1, out int r2, out int k1, out int k2))
                                {
                                    _d.I32(r1);
                                    _d.I32(r2);
                                    _d.I32(k1);
                                    _d.I32(k2);
                                    _w.Write(XlsbRecordType.MergeCell, _d);
                                }
                            }

                            _w.Write(XlsbRecordType.EndMergeCells);
                        }

                        break;
                    }

                    case "rowBreaks":
                        Features().Breaks(c, true);
                        break;
                    case "colBreaks":
                        Features().Breaks(c, false);
                        break;
                    case "ignoredErrors":
                        Features().IgnoredErrors(c);
                        break;
                    case "conditionalFormatting":
                        XlsbConditionalFormatting.FromXml(c, _w, Features(), loss);
                        break;
                    case "tableParts":
                    {
                        var parts = c.Elements("tablePart").ToList();
                        if (parts.Count > 0)
                        {
                            _d.U32((uint)parts.Count);
                            _w.Write(XlsbRecordType.BeginListParts, _d);
                            foreach (MarkupNode tp in parts)
                            {
                                _d.NullableWideString(tp.GetAttribute(XlsbMarkup.RelationshipNamespace, "id"));
                                _w.Write(XlsbRecordType.ListPart, _d);
                            }

                            _w.Write(XlsbRecordType.EndListParts);
                        }

                        break;
                    }

                    case "autoFilter":
                        XlsbFilters.FromXml(c, _w, _d, loss);
                        break;
                    case "dataValidations":
                        Features().DataValidations(c);
                        break;
                    case "sheetProtection":
                        Features().Protection(c);
                        break;
                    case "hyperlinks":
                        foreach (MarkupNode h in c.Elements("hyperlink"))
                        {
                            if (XlsbAddress.TryParseRange(h.Str("ref"), out int r1, out int r2, out int k1, out int k2))
                            {
                                _d.I32(r1);
                                _d.I32(r2);
                                _d.I32(k1);
                                _d.I32(k2);
                                string? rid = h.GetAttribute(XlsbMarkup.RelationshipNamespace, "id");
                                _d.NullableWideString(string.IsNullOrEmpty(rid) ? null : rid);
                                _d.WideString(h.Str("location"));
                                _d.WideString(h.Str("tooltip"));
                                _d.WideString(h.Str("display"));
                                _w.Write(XlsbRecordType.HLink, _d);
                            }
                        }

                        break;
                    case "printOptions":
                        _d.U16((c.Bool("horizontalCentered") ? 1 : 0) | (c.Bool("verticalCentered") ? 2 : 0) | (c.Bool("headings") ? 4 : 0) | (c.Bool("gridLines") ? 8 : 0) | 0x10);
                        _w.Write(XlsbRecordType.PrintOptions, _d);
                        break;
                    case "pageMargins":
                        _d.Number(c.Dbl("left", 0.7));
                        _d.Number(c.Dbl("right", 0.7));
                        _d.Number(c.Dbl("top", 0.75));
                        _d.Number(c.Dbl("bottom", 0.75));
                        _d.Number(c.Dbl("header", 0.3));
                        _d.Number(c.Dbl("footer", 0.3));
                        _w.Write(XlsbRecordType.Margins, _d);
                        break;
                    case "pageSetup":
                        WritePageSetup(c);
                        break;
                    case "headerFooter":
                        WriteHeaderFooter(c);
                        break;
                    case "drawing":
                        WriteRel(XlsbRecordType.Drawing, c);
                        break;
                    case "legacyDrawing":
                        WriteRel(XlsbRecordType.LegacyDrawing, c);
                        break;
                    default:
                        loss.Report("loss.xlsb-sheet-element", "worksheet element " + c.LocalNameString, 1,
                            "The worksheet element '" + c.LocalNameString + "' has no binary form written here and is left out.");
                        break;
                }
            }

            _w.Write(XlsbRecordType.EndSheet);
        }

        private void WriteRel(int type, MarkupNode c)
        {
            string? rid = c.GetAttribute(XlsbMarkup.RelationshipNamespace, "id");
            _d.NullableWideString(rid);
            _w.Write(type, _d);
        }

        private void WriteSheetPr(MarkupNode pr)
        {
            MarkupNode outline = pr.Element("outlinePr");
            MarkupNode page = pr.Element("pageSetUpPr");
            MarkupNode tab = pr.Element("tabColor");
            int flags = (page.Bool("autoPageBreaks", true) ? 1 : 0) | (pr.Bool("published", true) ? 8 : 0) | (outline.Bool("applyStyles") ? 32 : 0)
                | (outline.Bool("summaryBelow", true) ? 64 : 0) | (outline.Bool("summaryRight", true) ? 128 : 0) | (page.Bool("fitToPage") ? 256 : 0)
                | (outline.Bool("showOutlineSymbols", true) ? 1024 : 0) | (pr.Bool("filterMode") ? 1 << 16 : 0) | (pr.Bool("enableFormatConditionsCalculation", true) ? 1 << 17 : 0);
            _d.U8(flags & 0xFF);
            _d.U8((flags >> 8) & 0xFF);
            _d.U8((flags >> 16) & 0xFF);
            (tab.IsNull ? new XlsbColor(0, 64, 0, 0) : XlsbColor.FromXml(tab)).Write(_d);
            _d.I32(-1);
            _d.I32(-1);
            _d.WideString(pr.Str("codeName"));
            _w.Write(XlsbRecordType.WsProp, _d);
        }

        private void WriteViews(MarkupNode views)
        {
            var list = views.Elements("sheetView").ToList();
            if (list.Count == 0)
            {
                return;
            }

            _w.Write(XlsbRecordType.BeginWsViews);
            foreach (MarkupNode v in list)
            {
                int flags = (v.Bool("windowProtection") ? 1 : 0) | (v.Bool("showFormulas") ? 2 : 0) | (v.Bool("showGridLines", true) ? 4 : 0)
                    | (v.Bool("showRowColHeaders", true) ? 8 : 0) | (v.Bool("showZeros", true) ? 16 : 0) | (v.Bool("rightToLeft") ? 32 : 0) | (v.Bool("tabSelected") ? 64 : 0)
                    | (v.Bool("showRuler", true) ? 128 : 0) | (v.Bool("showOutlineSymbols", true) ? 256 : 0) | (v.Bool("defaultGridColor", true) ? 512 : 0);
                string view = v.Str("view", "normal");
                int top = 0;
                int left = 0;
                if (v.GetAttribute("topLeftCell") is { } tl)
                {
                    XlsbAddress.TryCell(tl, out top, out left);
                }

                _d.U16(flags);
                _d.I32(view == "pageBreakPreview" ? 1 : view == "pageLayout" ? 2 : 0);
                _d.I32(top);
                _d.I32(left);
                _d.U8(v.Int("colorId", 64));
                _d.U8(0);
                _d.U16(0);
                _d.U16(v.Int("zoomScale", 100));
                _d.U16(v.Int("zoomScaleNormal", 100));
                _d.U16(v.Int("zoomScaleSheetLayoutView"));
                _d.U16(v.Int("zoomScalePageLayoutView"));
                _d.I32(v.Int("workbookViewId"));
                _w.Write(XlsbRecordType.BeginWsView, _d);
                foreach (MarkupNode c in v.ChildElements)
                {
                    if (c.TryRaw(out int t, out byte[] data))
                    {
                        _w.Write(t, data);
                    }
                    else if (c.Is("pane"))
                    {
                        int pt = 0;
                        int pl = 0;
                        if (c.GetAttribute("topLeftCell") is { } ptl)
                        {
                            XlsbAddress.TryCell(ptl, out pt, out pl);
                        }

                        string state = c.Str("state", "split");
                        _d.Number(c.Dbl("xSplit"));
                        _d.Number(c.Dbl("ySplit"));
                        _d.I32(pt);
                        _d.I32(pl);
                        _d.I32(Math.Max(0, Array.IndexOf(Panes, c.Str("activePane", "topLeft"))));
                        _d.U8((state is "frozen" or "frozenSplit" ? 1 : 0) | (state == "frozenSplit" ? 2 : 0));
                        _w.Write(XlsbRecordType.Pane, _d);
                    }
                    else if (c.Is("selection"))
                    {
                        int row = 0;
                        int col = 0;
                        if (c.GetAttribute("activeCell") is { } ac)
                        {
                            XlsbAddress.TryCell(ac, out row, out col);
                        }

                        string[] refs = c.Str("sqref", XlsbAddress.Cell(row, col)).Split(' ', StringSplitOptions.RemoveEmptyEntries);
                        _d.I32(Math.Max(0, Array.IndexOf(Panes, c.Str("pane", "topLeft"))));
                        _d.I32(row);
                        _d.I32(col);
                        _d.I32(0);
                        _d.I32(refs.Length);
                        foreach (string rf in refs)
                        {
                            if (!XlsbAddress.TryParseRange(rf, out int r1, out int r2, out int c1, out int c2))
                            {
                                continue;
                            }

                            _d.I32(r1);
                            _d.I32(r2);
                            _d.I32(c1);
                            _d.I32(c2);
                        }

                        _w.Write(XlsbRecordType.Sel, _d);
                    }
                }

                _w.Write(XlsbRecordType.EndWsView);
            }

            _w.Write(XlsbRecordType.EndWsViews);
        }

        private void WriteFormatPr(MarkupNode c)
        {
            _d.U32(c.GetAttribute("defaultColWidth") is not null ? (uint)Math.Round(c.Dbl("defaultColWidth") * 256) : 0xFFFFFFFF);
            _d.U16(c.Int("baseColWidth", 8));
            _d.U16((int)Math.Round(c.Dbl("defaultRowHeight", 15) * 20));
            _d.U16((c.Bool("customHeight") ? 1 : 0) | (c.Bool("zeroHeight") ? 2 : 0) | (c.Bool("thickTop") ? 4 : 0) | (c.Bool("thickBottom") ? 8 : 0));
            _d.U8(c.Int("outlineLevelRow"));
            _d.U8(c.Int("outlineLevelCol"));
            _w.Write(XlsbRecordType.WsFmtInfo, _d);
        }

        private void WriteCols(MarkupNode cols)
        {
            var list = cols.Elements("col").ToList();
            if (list.Count == 0)
            {
                return;
            }

            _w.Write(XlsbRecordType.BeginColInfos);
            foreach (MarkupNode c in list)
            {
                _d.I32(c.Int("min", 1) - 1);
                _d.I32(c.Int("max", c.Int("min", 1)) - 1);
                _d.U32((uint)Math.Round(c.Dbl("width", 8.43) * 256));
                _d.I32(c.Int("style"));
                int flags = (c.Bool("hidden") ? 1 : 0) | (c.Bool("customWidth") ? 2 : 0) | (c.Bool("bestFit") ? 4 : 0) | (c.Bool("phonetic") ? 8 : 0)
                    | ((c.Int("outlineLevel") & 7) << 8) | (c.Bool("collapsed") ? 0x1000 : 0);
                _d.U16(flags);
                _w.Write(XlsbRecordType.ColInfo, _d);
            }

            _w.Write(XlsbRecordType.EndColInfos);
        }

        private void WritePageSetup(MarkupNode c)
        {
            _d.I32(c.Int("paperSize", 1));
            _d.I32(c.Int("scale", 100));
            _d.I32(c.Int("horizontalDpi", 600));
            _d.I32(c.Int("verticalDpi", 600));
            _d.I32(c.Int("copies", 1));
            _d.I32(c.Int("firstPageNumber", 1));
            _d.I32(c.Int("fitToWidth", 1));
            _d.I32(c.Int("fitToHeight", 1));
            int flags = (c.Str("pageOrder", "downThenOver") == "overThenDown" ? 1 : 0) | (c.Str("orientation") == "landscape" ? 2 : 0) | (c.Str("orientation") == "default" ? 0 : 0)
                | (c.Bool("blackAndWhite") ? 8 : 0) | (c.Bool("draft") ? 16 : 0) | (c.Bool("useFirstPageNumber") ? 0x80 : 0);
            _d.U16(flags);
            _d.NullableWideString(c.GetAttribute(XlsbMarkup.RelationshipNamespace, "id"));
            _w.Write(XlsbRecordType.PageSetup, _d);
        }

        private void WriteHeaderFooter(MarkupNode c)
        {
            _d.U16((c.Bool("differentOddEven") ? 1 : 0) | (c.Bool("differentFirst") ? 2 : 0) | (c.Bool("scaleWithDoc", true) ? 4 : 0) | (c.Bool("alignWithMargins", true) ? 8 : 0));
            foreach (string name in new[] { "oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter" })
            {
                MarkupNode n = c.Element(name);
                _d.NullableWideString(n.IsNull ? null : n.InnerText);
            }

            _w.Write(XlsbRecordType.BeginHeaderFooter, _d);
            _w.Write(XlsbRecordType.EndHeaderFooter);
        }

        // ------------------------------------------------------------ cells

        private void WriteSheetData(MarkupNode sheetData)
        {
            _w.Write(XlsbRecordType.BeginSheetData);
            foreach (MarkupNode m in root.ChildElements)
            {
                if (m.TryRaw(out int bt, out byte[] bd) && m.GetAttribute("d") == "b")
                {
                    _w.Write(bt, bd);
                }
            }

            // Rows that only an array reaches, written in order among those of the sheet.
            var unheld = new Queue<int>(_arrays.Rows);
            foreach ((int r, MarkupNode row) in Rows(sheetData))
            {
                while (unheld.TryPeek(out int u) && u <= r)
                {
                    unheld.Dequeue();
                    if (u < r)
                    {
                        WriteRow(u, default);
                    }
                }

                WriteRow(r, row);
            }

            while (unheld.TryDequeue(out int u))
            {
                WriteRow(u, default);
            }

            foreach (MarkupNode m in root.ChildElements)
            {
                if (m.TryRaw(out int et, out byte[] ed) && m.GetAttribute("d") == "e")
                {
                    _w.Write(et, ed);
                }
            }

            _w.Write(XlsbRecordType.EndSheetData);
        }

        private static IEnumerable<(int Row, MarkupNode Node)> Rows(MarkupNode sheetData)
        {
            int next = 0;
            foreach (MarkupNode row in sheetData.Elements("row"))
            {
                int r = row.GetAttribute("r") is not null ? row.Int("r") - 1 : next;
                next = r + 1;
                yield return (r, row);
            }
        }

        private static List<(int Col, MarkupNode Node)> Cells(MarkupNode row)
        {
            var cells = new List<(int Col, MarkupNode Node)>();
            int next = 0;
            foreach (MarkupNode c in row.Elements("c"))
            {
                int col = next;
                if (c.GetAttribute("r") is { } address && XlsbAddress.TryCell(address, out _, out int ac))
                {
                    col = ac;
                }

                cells.Add((col, c));
                next = col + 1;
            }

            return cells;
        }

        // The arrays whose formula is on the first cell of the range and can be encoded. Any other is written as an ordinary formula, so no
        // cell ever points at an array record that is not there.
        private void CoverArrays(MarkupNode sheetData)
        {
            foreach ((int r, MarkupNode row) in Rows(sheetData))
            {
                foreach ((int col, MarkupNode c) in Cells(row))
                {
                    MarkupNode f = c.Element("f");
                    if (f.IsNull || f.Str("t") != "array" || !XlsbAddress.TryParseRange(f.Str("ref"), out int r1, out int r2, out int c1, out int c2)
                        || r1 != r || c1 != col || Parse(f.InnerText, r, col) is not { } node || CallsPython(node))
                    {
                        continue;
                    }

                    bool exact = XlsbFormula.TryEncode(node, cx, XlsbFormulaKind.Array, r, col, out byte[] rgce, out byte[] rgcb, out string? problem);
                    if (rgce.Length == 0)
                    {
                        continue;
                    }

                    if (!exact)
                    {
                        loss.Report("loss.xlsb-formula-approximated", "formula written approximately", 1, "A formula could not be encoded exactly: " + problem);
                    }

                    _arrays.Add(r1, r2, c1, c2, new ArrayFormula(r1, r2, c1, c2, rgce, rgcb));
                }
            }
        }

        private void WriteRow(int r, MarkupNode row)
        {
            List<(int Col, MarkupNode Node)> cells = Cells(row);
            if (_arrays.HasRow(r))
            {
                var held = new Dictionary<int, MarkupNode>();
                foreach ((int col, MarkupNode node) in cells)
                {
                    held[col] = node;
                }

                cells = [.. _arrays.Columns(r, held.Keys).Select(col => (col, held.GetValueOrDefault(col)))];
            }

            WriteRowHeader(row, r, cells);
            foreach ((int col, MarkupNode node) in cells)
            {
                if (node.IsNull)
                {
                    _unheldStyle = row.Bool("customFormat") ? row.Int("s") : _columnStyles.Find(x => col >= x.First && col <= x.Last).Style;
                }

                WriteCell(r, col, node);
            }

            foreach (MarkupNode extra in row.ChildElements)
            {
                if (extra.TryRaw(out int t, out byte[] data))
                {
                    _w.Write(t, data);
                    _w.Write(t, data);
                }
            }
        }

        private void WriteRowHeader(MarkupNode row, int r, List<(int Col, MarkupNode Node)> cells)
        {
            _d.I32(r);
            _d.I32(row.Int("s"));
            double ht = row.GetAttribute("ht") is not null ? row.Dbl("ht") : _defaultRowHeight;
            _d.U16((int)Math.Round(ht * 20));
            int b1 = (row.Bool("thickTop") ? 1 : 0) | (row.Bool("thickBot") ? 2 : 0);
            int b2 = (row.Int("outlineLevel") & 7) | (row.Bool("collapsed") ? 8 : 0) | (row.Bool("hidden") ? 16 : 0) | (row.Bool("customHeight") ? 32 : 0) | (row.Bool("customFormat") ? 64 : 0);
            _d.U8(b1);
            _d.U8(b2);
            _d.U8(row.Bool("ph") ? 1 : 0);
            // One span per block of 1,024 columns that holds a cell ([MS-XLSB] §2.5.9).
            var spans = new SortedDictionary<int, (int Min, int Max)>();
            foreach ((int col, _) in cells)
            {
                int seg = col / 1024;
                spans[seg] = spans.TryGetValue(seg, out (int Min, int Max) s) ? (Math.Min(s.Min, col), Math.Max(s.Max, col)) : (col, col);
            }

            _d.U32((uint)spans.Count);
            foreach ((int min, int max) in spans.Values)
            {
                _d.I32(min);
                _d.I32(max);
            }

            _w.Write(XlsbRecordType.RowHdr, _d);
        }

        private void CellHead(int col, MarkupNode c)
        {
            _d.I32(col);
            _d.I32((c.IsNull ? _unheldStyle : c.Int("s")) & 0xFFFFFF);
        }

        private void WriteCell(int row, int col, MarkupNode c)
        {
            MarkupNode f = c.Element("f");
            MarkupNode v = c.Element("v");
            string type = c.Str("t", "n");
            string text = v.IsNull ? string.Empty : v.InnerText;
            ArrayFormula? array = _arrays.Find(row, col);
            if (array is not null && !f.IsNull && (array.R1 != row || array.C1 != col))
            {
                array = null;
            }

            if (!f.IsNull || array is not null)
            {
                bool hasValue = !v.IsNull;
                // A formula cell holds its text itself; the other cells of an array are read as constants and may hold it elsewhere.
                if (type is "s" or "inlineStr" or "d")
                {
                    if (type == "s")
                    {
                        IReadOnlyList<string> strings = sharedStrings();
                        text = int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int at) && at >= 0 && at < strings.Count ? strings[at] : string.Empty;
                    }
                    else if (type == "inlineStr")
                    {
                        text = StringItem(c.Element("is"));
                        hasValue = true;
                    }

                    type = "str";
                }

                WriteFormulaCell(row, col, c, f, type, text, hasValue, array);
                return;
            }

            switch (type)
            {
                case "s":
                    CellHead(col, c);
                    _d.U32(uint.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint idx) ? idx : 0);
                    _w.Write(XlsbRecordType.CellIsst, _d);
                    return;
                case "b":
                    CellHead(col, c);
                    _d.U8(text is "1" or "true" ? 1 : 0);
                    _w.Write(XlsbRecordType.CellBool, _d);
                    return;
                case "e":
                    CellHead(col, c);
                    _d.U8(CalcErrors.TryParse(text, out CalcError e) ? XlsbFormula.ErrorToCode(e, out _) : 0x0F);
                    _w.Write(XlsbRecordType.CellError, _d);
                    return;
                case "str":
                    CellHead(col, c);
                    _d.WideString(text);
                    _w.Write(XlsbRecordType.CellSt, _d);
                    return;
                case "inlineStr":
                    InlineString(col, c);
                    return;
                case "d":
                    loss.Report("loss.xlsb-date-text", "ISO 8601 date cells", 1, "A cell holding an ISO 8601 date as text (t=\"d\") is written as text.");
                    CellHead(col, c);
                    _d.WideString(text);
                    _w.Write(XlsbRecordType.CellSt, _d);
                    return;
            }

            if (v.IsNull)
            {
                CellHead(col, c);
                _w.Write(XlsbRecordType.CellBlank, _d);
                return;
            }

            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
            {
                CellHead(col, c);
                _d.WideString(text);
                _w.Write(XlsbRecordType.CellSt, _d);
                return;
            }

            CellHead(col, c);
            if (number == Math.Floor(number) && number >= -(1 << 29) && number < (1 << 29) && !(number == 0 && double.IsNegative(number)))
            {
                // RkNumber ([MS-XLSB] §2.5.123): a signed integer in 30 bits.
                _d.U32(((uint)(int)number << 2) | 2);
                _w.Write(XlsbRecordType.CellRk, _d);
            }
            else
            {
                _d.Number(number);
                _w.Write(XlsbRecordType.CellReal, _d);
            }
        }

        // The text of a string item without its formatting and phonetic runs (ECMA-376 Part 1 §18.4.8).
        internal static string StringItem(MarkupNode item)
        {
            var text = new System.Text.StringBuilder();
            foreach (MarkupNode child in item.ChildElements)
            {
                if (child.Is("t"))
                {
                    text.Append(XlsbSharedStringsPart.Decode(child.InnerText));
                }
                else if (child.Is("r"))
                {
                    text.Append(XlsbSharedStringsPart.Decode(child.Element("t").InnerText));
                }
            }

            return text.ToString();
        }

        private void InlineString(int col, MarkupNode c)
        {
            MarkupNode isNode = c.Element("is");
            bool rich = isNode.Elements("r").Any();
            CellHead(col, c);
            if (!rich)
            {
                var sb = new System.Text.StringBuilder();
                foreach (MarkupNode t in isNode.Elements("t"))
                {
                    sb.Append(XlsbSharedStringsPart.Decode(t.InnerText));
                }

                _d.WideString(sb.ToString());
                _w.Write(XlsbRecordType.CellSt, _d);
                return;
            }

            var text = new System.Text.StringBuilder();
            var runs = new List<(int Start, int Font)>();
            foreach (MarkupNode r in isNode.ChildElements)
            {
                if (r.Is("t"))
                {
                    text.Append(XlsbSharedStringsPart.Decode(r.InnerText));
                }
                else if (r.Is("r"))
                {
                    MarkupNode rpr = r.Element("rPr");
                    int font = 0;
                    if (rpr.IsNull && runs.Count == 0)
                    {
                        text.Append(XlsbSharedStringsPart.Decode(r.Element("t").InnerText));
                        continue;
                    }

                    if (!rpr.IsNull)
                    {
                        XlsbFont fnt = XlsbFont.FromXml(rpr);
                        font = fonts.Find(fnt);
                        if (font < 0)
                        {
                            fonts.Fonts.Add(fnt);
                            fonts.Grew = true;
                            font = fonts.Fonts.Count - 1;
                        }
                    }

                    runs.Add((text.Length, font));
                    text.Append(XlsbSharedStringsPart.Decode(r.Element("t").InnerText));
                }
            }

            _d.U8(1);
            _d.WideString(text.ToString());
            _d.U32((uint)runs.Count);
            foreach ((int s, int fnt) in runs)
            {
                _d.U16(s);
                _d.U16(fnt);
            }

            _w.Write(XlsbRecordType.CellRString, _d);
        }

        private FormulaNode? Parse(string text, int row, int col)
        {
            var options = new FormulaParserOptions { Limits = context.Limits };
            if (FormulaParser.TryParse(text, out FormulaNode? node, out FormulaSyntaxError error, options))
            {
                return node;
            }

            loss.Report("loss.xlsb-formula-unparsed", "formula that could not be parsed", 1,
                "The formula of " + XlsbAddress.Cell(row, col) + " in " + partName + " could not be parsed (" + error.Code + "); the cell keeps its value only.");
            return null;
        }

        private void WriteFormulaCell(int row, int col, MarkupNode c, MarkupNode f, string type, string text, bool hasValue, ArrayFormula? array)
        {
            string ft = f.IsNull ? string.Empty : f.Str("t");
            byte[] rgce = [];
            byte[] rgcb = [];
            FormulaNode? node = null;
            if (array is not null)
            {
                // Every cell of an array points at its first cell ([MS-XLSB] §2.5.98.40 PtgExp).
                rgce = new byte[5];
                rgce[0] = 0x01;
                BitConverter.TryWriteBytes(rgce.AsSpan(1), array.R1);
                rgcb = BitConverter.GetBytes(array.C1);
            }
            else if (ft == "shared")
            {
                int si = f.Int("si");
                string body = f.InnerText;
                if (body.Length > 0)
                {
                    FormulaNode? master0 = Parse(body, row, col);
                    if (master0 is not null)
                    {
                        _shared[si] = (master0, row, col);
                        node = master0;
                    }
                }
                else if (_shared.TryGetValue(si, out (FormulaNode Node, int Row, int Column) m))
                {
                    node = FormulaTranslator.Translate(m.Node, row - m.Row, col - m.Column);
                }
            }
            else if (ft == "dataTable")
            {
                loss.Report("loss.xlsb-data-table", "data table formulas", 1, "A data table is written as its cached values.");
            }
            else
            {
                node = Parse(f.InnerText, row, col);
            }

            if (node is not null && !cx.HasPythonScripts && CallsPython(node))
            {
                loss.Report("loss.xlsb-formula-python", "Python formulas", 1, "A formula that calls PY is written as its cached value: Excel does not open an .xlsb file that holds it without the workbook's script part.");
                node = null;
            }

            if (node is not null)
            {
                if (!XlsbFormula.TryEncode(node, cx, XlsbFormulaKind.Cell, row, col, out rgce, out rgcb, out string? problem))
                {
                    loss.Report("loss.xlsb-formula-approximated", "formula written approximately", 1, "A formula could not be encoded exactly: " + problem);
                }
            }

            bool alwaysCalc = f.Bool("ca") || !hasValue;
            if (rgce.Length == 0)
            {
                // No formula could be written: keep the value.
                WriteValueOnly(row, col, c, type, text);
                return;
            }

            int type2 = type switch { "str" => XlsbRecordType.FmlaString, "b" => XlsbRecordType.FmlaBool, "e" => XlsbRecordType.FmlaError, _ => XlsbRecordType.FmlaNum };
            CellHead(col, c);
            switch (type2)
            {
                case XlsbRecordType.FmlaString: _d.WideString(text); break;
                case XlsbRecordType.FmlaBool: _d.U8(text is "1" or "true" ? 1 : 0); break;
                case XlsbRecordType.FmlaError: _d.U8(CalcErrors.TryParse(text, out CalcError e) ? XlsbFormula.ErrorToCode(e, out _) : 0x0F); break;
                default:
                    _d.Number(double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double n) ? n : 0);
                    break;
            }

            _d.U16(alwaysCalc ? 1 : 0);
            _d.U32((uint)rgce.Length);
            _d.Bytes(rgce);
            _d.U32((uint)rgcb.Length);
            _d.Bytes(rgcb);
            _w.Write(type2, _d);
            if (array is not null && array.R1 == row && array.C1 == col)
            {
                _d.I32(array.R1);
                _d.I32(array.R2);
                _d.I32(array.C1);
                _d.I32(array.C2);
                _d.U8(f.Bool("ca") ? 1 : 0);
                _d.U32((uint)array.Rgce.Length);
                _d.Bytes(array.Rgce);
                _d.U32((uint)array.Rgcb.Length);
                _d.Bytes(array.Rgcb);
                _w.Write(XlsbRecordType.ArrFmla, _d);
            }
        }

        private static bool CallsPython(FormulaNode node)
        {
            bool found = false;
            FormulaRewriter.Rewrite(node, n =>
            {
                found |= n is FunctionCallNode call && call.Name.EndsWith("PY", StringComparison.OrdinalIgnoreCase)
                    && FunctionCallNode.StripPrefix(call.Name).Equals("PY", StringComparison.OrdinalIgnoreCase);
                return null;
            });
            return found;
        }

        private void WriteValueOnly(int row, int col, MarkupNode c, string type, string text)
        {
            _ = row;
            CellHead(col, c);
            switch (type)
            {
                case "b":
                    _d.U8(text is "1" or "true" ? 1 : 0);
                    _w.Write(XlsbRecordType.CellBool, _d);
                    break;
                case "e":
                    _d.U8(CalcErrors.TryParse(text, out CalcError e) ? XlsbFormula.ErrorToCode(e, out _) : 0x0F);
                    _w.Write(XlsbRecordType.CellError, _d);
                    break;
                case "str":
                    _d.WideString(text);
                    _w.Write(XlsbRecordType.CellSt, _d);
                    break;
                default:
                    if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double n))
                    {
                        _d.Number(n);
                        _w.Write(XlsbRecordType.CellReal, _d);
                    }
                    else
                    {
                        _w.Write(XlsbRecordType.CellBlank, _d);
                    }

                    break;
            }
        }
    }
}
