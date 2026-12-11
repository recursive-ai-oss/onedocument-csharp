# RecursiveAI.OneDocument.Spreadsheets

**Read, edit, calculate and render Word, Excel and PowerPoint files in pure .NET (DOCX, XLSX, PPTX, legacy DOC, XLS and PPT, RTF and OpenDocument), keeping every part you don't touch byte for byte, about three times faster than the best managed alternative for each task (Open XML SDK, NPOI, ClosedXML and others). Not affiliated with Microsoft.**

This package is the spreadsheet part of OneDocument. It opens, edits and saves XLSX, XLSM, XLTX, XLSB and Flat OPC workbooks, reads legacy XLS and writes BIFF8 XLS, reads and writes CSV and TSV, streams rows and cells of very large sheets, and calculates: cached values are what you read, opening never recalculates, and `Workbook.Recalculate()` runs the formulas when you ask.

- **Lossless.** Parts you did not edit are written back byte-identical. Editing one cell rewrites only its sheet part; unknown row and cell attributes, `extLst` and `mc:AlternateContent` survive.
- **Compact.** Cells live in a columnar, sparse store: about 37 bytes per cell on a workbook with styles, strings and formulas, and about 0 bytes allocated per cell while iterating.
- **Streaming.** `XlsxStreamReader` and `XlsxStreamWriter` work forward-only at constant memory with no allocation per cell. `XlsbStreamReader` and `XlsStreamReader` read binary workbooks (`.xlsb`, `.xls`) the same way, and `Spreadsheet.Read<T>` and `Office.ExtractText` use them.
- **Typed rows.** Mark a `partial` class, struct or record with `[SpreadsheetRow]` and `Spreadsheet.Read<T>(path)` / `Spreadsheet.Write(path, rows)` move it to and from XLSX, CSV and TSV in one call, streaming. A source generator that ships in this package writes the binding when you compile, so there is no reflection and it works under trimming and NativeAOT.
- **Safe.** The format is found from the content, never the extension. Damage is reported as typed defects with cell addresses or part offsets, and resource limits are on by default.
- **No setup.** `Office.Open` reaches workbooks as soon as this package is referenced; no registration call is needed.
- **Legacy workbooks.** `Workbook.Open("old.xls")` reads Excel 2.0 to 2003 files (BIFF2 to BIFF8) into the same model, with a loss report (`Workbook.ImportLoss`); `Office.Convert("old.xls", "new.xlsx")` is one line. See `docs/xls.md`.
- **Excel's number formats** (TEXT and cell display, 14 locales) are a shared service in the core package.

```csharp
using RecursiveAI.OneDocument.Spreadsheets;
using RecursiveAI.OneDocument.Spreadsheets.Binding;
using RecursiveAI.OneDocument.Spreadsheets.Streaming;

Order[] orders = [new(1, "Ada", 120.5m), new(2, "Grace", 80m)];
Spreadsheet.Write("orders.xlsx", orders);                       // or .csv, .tsv
foreach (Order o in Spreadsheet.Read<Order>("orders.xlsx")) { }  // lazy, streaming

using var wb = Workbook.Open("sales.xlsx");
wb.Sheets[0]["B2"].SetNumber(1200);
wb.Save();                                    // atomic replace; only the edited sheet part changes

double total = 0;
using XlsxStreamReader book = XlsxStreamReader.Open("sales.xlsx");
using SheetCursor sheet = book.OpenSheet(0);
while (sheet.ReadRow())
{
    while (sheet.ReadCell())
    {
        if (sheet.Kind == CellValueKind.Number) { total += sheet.Number; }
    }
}

[SpreadsheetRow(Sheet = "Orders")]
public partial record Order(int Id, string Customer, decimal Total);
```

See the [repository](https://github.com/recursive-ai-oss/onedocument-csharp) for the support table and measurements, and the [changelog](https://github.com/recursive-ai-oss/onedocument-csharp/blob/main/CHANGELOG.md).

Licensed `MIT OR Apache-2.0`, © Recursive AI, LLC. Not affiliated with Microsoft or with any other product or company named OneDocument.
