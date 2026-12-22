# OneDocument

[Website](https://recursiveai.org/onedocument/) · [Docs](https://recursiveai.org/onedocument/docs/) · [Cookbook](https://recursiveai.org/onedocument/cookbook/)

> [!WARNING]
> **Don't rely on redaction yet.** In versions 1.0.0 to 1.0.2, redaction can leave some of the text in Word, Excel and PowerPoint files, even when the report says `Verified`. Treat files you have already redacted as if the text were still in them. We're working on a fix.

**Read, edit, calculate and render Word, Excel and PowerPoint files in
pure .NET: DOCX, XLSX and PPTX, the legacy DOC, XLS and PPT, RTF and
OpenDocument. Every part you don't touch is written back byte for byte,
formulas recalculate, documents render to tagged PDF, and it is about
three times faster than the best managed alternative for each task (Open
XML SDK, NPOI, ClosedXML and others).** No native code, no Office installation, nothing touches the
network or runs a macro. Stable since 1.0, with the public API under
semantic versioning. Not affiliated with Microsoft.

[![NuGet](https://img.shields.io/nuget/v/RecursiveAI.OneDocument)](https://www.nuget.org/packages/RecursiveAI.OneDocument)
[![.NET 10](https://img.shields.io/badge/.NET-10.0-512BD4)](#install)
[![License](https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-blue)](#license)

```csharp
using RecursiveAI.OneDocument;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Spreadsheets;

// A workbook from nothing: formulas recalculate, and it renders to PDF.
using (Workbook wb = Workbook.Create())
{
    Worksheet sheet = wb.Sheets[0];
    sheet["B2"].SetNumber(100);
    sheet["B3"].SetNumber(200);
    sheet["B1"].Formula = "SUM(B2:B3)";
    wb.Recalculate();
    Console.WriteLine(sheet["B1"].Number);            // 300
    wb.SaveAs("sales.xlsx");
}
Office.Convert("sales.xlsx", "sales.pdf");             // PDF needs the Rendering package (in .All)

// Edit an existing Word file: everything you do not touch is written back byte for byte.
using (Document doc = Document.Open("contract.docx"))  // the format comes from the content, never the extension
{
    doc.Paragraphs.First().SetText("Master services agreement");
    doc.Save();                                        // atomic; only word/document.xml changes
}
Console.WriteLine(Office.ExtractText("contract.docx"));
```

## Why OneDocument

- **Edits that keep the file.** `Document`, `Workbook` and `Presentation`
  are views over the file's own markup. Untouched parts are copied as
  stored, never recompressed; an edit keeps unknown elements, extensions
  and `mc:AlternateContent` in order. Over 4,900 real-world Office files,
  111,239 of 111,239 parts came back byte-identical.
- **Every Office format, one API.** OOXML (including XLSB), the legacy
  binary DOC, XLS and PPT, RTF, ODT, ODS and ODP, CSV, HTML and Markdown,
  read through the same three models; password-protected files open.
  Conversions between formats report what they lose
  ([formats](docs/support.md#formats)).
- **Calculation and rendering, measured against Office.** Recalculation
  gives the same value Excel saved for 99.5% of formulas in 354 public
  workbooks (93% to 95% on harder sets of bug-report and converted files). Layout follows Word, Excel and PowerPoint's rules and is
  checked against Office's own PDF export: page counts agreed on every
  case tested. Output is tagged PDF that passes PDF/UA-1, or PNG, JPEG,
  TIFF, WebP and SVG pages. The gaps are listed
  ([checks and gaps](docs/support.md#checks)).
- **Fast and small.** Against the fastest managed alternative for each
  task (single thread, median time; below 1 is faster):

  | Task | OneDocument ÷ fastest alternative |
  |---|---|
  | Open a 1,000-page DOCX | 0.17 (Open XML SDK) |
  | Edit one paragraph and save, medium DOCX | 0.19 (Open XML SDK) |
  | Extract all text, 10,000-row XLSX | 0.07 (Open XML SDK reader) |
  | Recalculate after one input changes, 50,000 rows | 0.07 (NPOI) |
  | Fill an XLSX template, 5,000 items | 0.08 (ClosedXML.Report) |
  | Edit one slide and save to a file, 50-slide PPTX (slower: OneDocument flushes to disk; to a stream it is 0.89) | 2.35 (Open XML SDK) |

  Geometric mean over 49 tasks, against whichever of the Open XML SDK,
  NPOI, ClosedXML, EPPlus, MiniExcel, Sylvan and ExcelDataReader is
  fastest at each: 0.30. A workbook holds 37 bytes per cell
  in memory, against 79 for ClosedXML and 360 for NPOI. Every row,
  including the ones that lose, is in [bench/README.md](bench/README.md#published-rows-the-10-matrix).
- **Safe on files you did not write.** Damaged files are repaired where
  Office repairs them, and each repair is reported as a located defect;
  resource limits are on by default; macros, OLE payloads and external
  data are carried, never run. NativeAOT, trimming, WebAssembly, iOS and
  Android work.

## Install

```sh
dotnet add package RecursiveAI.OneDocument.All     # everything
```

Or only what you use: `RecursiveAI.OneDocument.Documents` (Word),
`.Spreadsheets` (Excel), `.Presentations` (PowerPoint), and
`.Rendering` for PDF and images. Referencing a package is enough; the
`Office` statics find it without a registration call. The command-line
tool is `dotnet tool install --global RecursiveAI.OneDocument.Tool`
(`onedocument convert deck.pptx deck.pdf`). Target framework `net10.0`.

## Where to go

- **Tasks:** [samples/](samples) has a small program for each common
  job: convert to PDF, fill a template, read and write rows of objects,
  extract text from a `.doc`, recalculate, accept tracked changes,
  sanitise, build documents from nothing.
- **Coming from another library:** [docs/migration/](docs/migration).
- **How it behaves, area by area:** [docs/](docs/README.md).
- **What is supported and what has been checked:** [docs/support.md](docs/support.md),
  with every gap stated.
- **Benchmarks:** [bench/README.md](bench/README.md).
- **Building from source:** [docs/building.md](docs/building.md).
- **What changed:** [CHANGELOG.md](CHANGELOG.md).

## License

Licensed under either of [MIT](LICENSE-MIT) or
[Apache-2.0](LICENSE-APACHE) at your option. Third-party notices are in
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

Copyright (c) Recursive AI, LLC. OneDocument is not affiliated with
Microsoft or with any other product or company named OneDocument. Word,
Excel and PowerPoint are Microsoft product names used here only to
describe the formats.
