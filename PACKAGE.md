# OneDocument

**Read, edit, calculate and render Word, Excel and PowerPoint files in pure .NET (DOCX, XLSX, PPTX, legacy DOC, XLS and PPT, RTF and OpenDocument), keeping every part you don't touch byte for byte, about three times faster than the best managed alternative for each task (Open XML SDK, NPOI, ClosedXML and others). Not affiliated with Microsoft.**

No native code, no Office installation, nothing touches the network or runs a macro. Formulas recalculate, conversions report what they lose, and documents, workbooks and decks render to tagged PDF or page images.

```sh
dotnet add package RecursiveAI.OneDocument.All
```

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

| Package | What it adds |
|---|---|
| `RecursiveAI.OneDocument.Documents` | Word: DOCX, DOC, RTF, ODT, HTML, Markdown, revisions, mail merge |
| `RecursiveAI.OneDocument.Spreadsheets` | Excel: XLSX, XLSB, XLS, ODS, CSV, calculation, streaming, typed rows |
| `RecursiveAI.OneDocument.Presentations` | PowerPoint: PPTX, PPT, ODP |
| `RecursiveAI.OneDocument.Rendering` | Layout, charts, SmartArt, equations; tagged PDF and page images |
| `RecursiveAI.OneDocument.All` | All of the above |
| `RecursiveAI.OneDocument.Tool` | The `onedocument` command: convert, render, extract, recalc, template, inspect, sanitize |

README, benchmarks and what has been checked: <https://github.com/recursive-ai-oss/onedocument-csharp>. Changelog: <https://github.com/recursive-ai-oss/onedocument-csharp/blob/main/CHANGELOG.md>.

Licensed `MIT OR Apache-2.0`, © Recursive AI, LLC. Not affiliated with Microsoft or with any other product or company named OneDocument. Word, Excel and PowerPoint are Microsoft product names used here only to describe the formats.
