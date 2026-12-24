# Changelog

All notable changes are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project follows [Semantic Versioning](https://semver.org/).

## [Unreleased]

## [1.1.0] - 2026-12-24

**Update if you open files from others, or if you recalculate workbooks.**

- **Small files could take minutes.** In 1.0.0 to 1.0.4 a file of a few kilobytes that repeats one thing thousands of times could keep a server busy for minutes or use up its memory, just by being opened, converted or edited. The cases we found are fixed; those that are left are listed below.
- **Common formulas gave wrong results.** `Recalculate` got formulas such as `SUMPRODUCT((A1:A10="x")*B1:B10)` wrong, some of them without an error. Results stored in a file were not touched until you recalculated. If you saved recalculated workbooks with formulas like the ones below, recalculate them with this version.

Imported HTML also looks different, closer to a browser; see "HTML import".

### Formulas that give other results

This is about formulas entered without the array entry: those set through `Cell.Formula`, and those in a file that are not array formulas.

- `SUMPRODUCT`, `MMULT`, `LOOKUP`, `INDEX`, `AGGREGATE` and other functions that work on whole arrays now keep the ranges inside them whole, as Excel does. Before, `SUMPRODUCT((A1:A10="x")*B1:B10)` or `SUMPRODUCT(1/COUNTIF(A1:A10,A1:A10))` gave `#VALUE!`, or a wrong number with no error when the formula stood in a row the range covers. The arguments that Excel still takes one value from are cut as Excel cuts them.
- A formula reached by `INDIRECT` or `OFFSET` that had not been calculated yet was read with its old value, or as 0, with no error. It is now calculated first, and a circle that goes through these functions is reported as one. One case is left: a chain of more than 16 formulas that each read the next one through a defined name that calls `INDIRECT` ends in `#REF!`.
- A range given to a function that takes one value, such as `LEN(C2:C4)`, took the wrong cell when the range did not start in row 1 or column A.
- `IFERROR`, `IFNA` and `SWITCH` now take the cell of the formula's own row or column from a range, as `IF` does.
- An array constant or a computed array given to a function that takes one value is worked element by element, so `SUM(LEN({"a","bb"}))` is 3.

### HTML import

HTML import now uses RecursiveAI.OneHtml 1.14.1 (was 1.5.1).

- Text inside headings and other sized elements is no longer enlarged twice: `<h1>Title <span>x</span></h1>` gave a span of 48 pt, now 24 pt, as in a browser. Documents can get longer or shorter by that.
- List items follow the centring or right alignment around them.
- More style rules take effect, among them `font:` with a percentage size. A percentage `line-height` is now a minimum line height, and text with `font-size: 0` comes out at 1 pt instead of full size.
- Content of a fixed-width table wider than the page can now run past the page edge when it is aligned right.

### Files that took minutes or gigabytes

Time and memory now grow in line with the file, unless a limit is named.

- **Word to PDF, images and SVG:** thousands of pages, sections, table rows, lists or `STYLEREF` fields; long page headers and footers; table styles with thousands of conditional entries. Styles based on one another are followed over at most `OfficeLimits.MaxRecursionDepth` (256) styles; the rest is left out and reported once as `docx.style-chain-too-long`.
- **Word to HTML, Markdown, OpenDocument and RTF, appending and the accessibility check:** thousands of footnotes, comments, styles or lists, and sections with headers.
- **PowerPoint and Excel to PDF:** many placeholders or hyperlinks, one chart or picture shown again and again, one long text in many cells. A picture is now stored once in the PDF, which makes some files much smaller. A file whose charts claim millions of points and are shown many times has the frames past a limit left empty, with the note `chart.reread-limit`.
- **Replacing text** with thousands of matches in one paragraph or rich-text cell, and **redacting** a `.pptx` with thousands of paragraphs in one shape. What is replaced or removed is unchanged.
- **OpenDocument** files with a long chain of parent styles: 68 KB took 41 seconds and 10 GB to open.
- **`.xlsx`** files that state one row in many pieces, and **`.xls`** files with thousands of sheets or one picture in thousands of shapes.
- **`.ppt`** files whose slide entries all name one slide: it is read once, and the others are reported as `ppt.slide-repeated`.

### Stopping long work

- Cancelling a recalculation on one thread did nothing until it had finished. The token is now looked at before every formula and while a long one runs.
- **After a cancelled recalculation, some formulas kept their old values for good:** the next `Recalculate` found nothing to do. It now calculates every formula again.
- Conditional formats, the export of Word files and workbooks to images and SVG, HTML and Markdown import and the template `html` tag now stop soon after the token is cancelled.

### Also fixed

- Pages of a laid-out workbook can be painted from several threads. Before, that could draw wrong numbers.
- Appending a document with `StyleConflict.UseSource` left the first paragraph or run using each replaced style without its style.

### Dependencies

- RecursiveAI.OneArchive 1.3.2 (was 1.2.1), which reads zip and compound files. It includes security fixes for damaged archives. A zip-based file whose end record does not match the number of its entries is now refused. A compound file with a stream name that lacks its closing null is read as before and now reports `packaging.cfb-bad-entry`. Redaction no longer reports a document as verified when an embedded OLE object has such a name; to remove the object, redact the paragraph that holds it.
- RecursiveAI.OneHtml 1.14.1 (was 1.5.1).

### Files that are now refused

These end in `OfficeLimitException`, which names the limit to raise. We found no ordinary file that comes near them.

- `.doc` files that name one long list of paragraph properties from hundreds of thousands of paragraphs (`MaxExpansionRatio`).
- `.odt` files that repeat one tracked deletion thousands of times, saving a workbook as `.ods`, HTML or Markdown when one long text in many cells adds up to more than the limit, and decks whose masters and layouts put more than about 524,000 shapes on all slides together (`MaxAllocationBytes`).
- Tables of more than about 134 million cells, rows times columns, when the cell model is built (`Table.Logical()`, and so PDF and images), and of more than about 33 million when written as Markdown (`MaxAllocationBytes`). HTML of 65 KB could state such a table, and the process ran out of memory.

### Still slow

If you open files from others, pass a `CancellationToken` with a time limit. These small files can still take from ten seconds to about two minutes:

- a page header of thousands of paragraphs in a document of many pages (also about 4 GB of memory), or many references to one very long bookmark, to PDF;
- one text of tens of thousands of characters in thousands of cells, to PDF;
- thousands of formulas or conditional formats that each read a whole column;
- HTML with thousands of style rules such as `div div div p` over thousands of paragraphs;
- HTML tables with thousands of rows and cells that span many of them (also about 3 GB of memory).

Inside one slide, one step of laying out a Word document, or one function over a very large range, the token is still looked at late.

## [1.0.4] - 2026-12-24

This release fixes files that can end your process and sanitising that left content behind. If you open files from others, update.

**Check workbooks you sanitised with 1.0.0 to 1.0.3.** If a sheet had hidden rows or columns in a table or PivotTable, they were shown with their contents and reported as removed. This version leaves them hidden and lists them as kept: in the original, delete their contents with a spreadsheet program, then sanitise it again. Visible form controls (buttons, check boxes, lists) were deleted: sanitise again from the original.

### Files that end the process

- **A small, specially made file can end a process that uses 1.0.0 to 1.0.3.** Converting, editing, recalculating or redacting it overflowed the stack, and an application cannot catch that. The causes: long directory chains in an embedded compound file when redacting, very long formulas (also in `.xls` and `.xlsb`), names that refer to each other, nested values in document properties, table depths claimed by `.doc` files, chains of styles or related parts when documents or slides are appended or copied, pivot tables with thousands of row fields, charts with endless category levels, footnotes, endnotes and comments that lead back to themselves when saving as RTF, chains of comment replies when one is removed, and deeply nested elements on a thread with a small stack. Each now ends in `OfficeLimitException`, a defect with its place, an error value, or a loss entry that names the place.
- Opening an RTF file of a few bytes that claims a very large table nesting level (`\itap`) took time and memory without bound. A level past `OfficeLimits.MaxRecursionDepth` (at most 1000 counts) or past a third of `OfficeLimits.MaxXmlDepth` (85 by default) now ends in `OfficeLimitException` with its place; `.doc` files have the same bound.
- Replacing or redacting a document whose fields were nested thousands deep took minutes or ran out of memory, from a file of a few kilobytes. Fields nested deeper than `OfficeLimits.MaxRecursionDepth` now end both with `OfficeLimitException` and its place; opening such a file and extracting its text work as before.
- Splitting a document, or saving it as OpenDocument, took minutes when thousands of styles were based on one another. Splitting now refuses a chain longer than `OfficeLimits.MaxRecursionDepth` with `OfficeLimitException`, the OpenDocument export looks no further up a chain than that, and it no longer slows down with the square of the number of styles.
- Sanitising a document with thousands of header or footer parts took minutes.
- Saving a document as RTF or OpenDocument ran out of memory when a table cell or row of a small file claimed millions of columns (`w:gridSpan`, `w:gridBefore`). A row is now written with at most 1000 columns and a document with at most a million added ones, the text of the cells is kept, and the loss list says so.
- Opening, converting or extracting the text of a `.doc` file of a few kilobytes ran out of memory when it claimed hundreds of millions of characters. The text is now bounded by what the file holds; a cut-off file still opens with the text that is there.
- Converting a workbook to PDF or HTML listed every cell of every merged range, so a file of a few kilobytes with ranges over whole rows ran out of memory. Merged ranges are now looked up instead.
- Saving a workbook with a few cells far apart as HTML or Markdown ran out of memory, writing the empty cells and rows between them. The export now ends in `OfficeLimitException`, naming the sheet, once empty cells and rows, over all sheets, pass what `OfficeLimits.MaxAllocationBytes` allows (about 16 million by default); cells with content do not count.
- Saving a document as HTML ran until memory was used up when a footnote or endnote referred back to itself, and `CommentCollection.Reply` never returned when comments replied to each other. In HTML, RTF and OpenDocument a note or comment is now written at most once inside other notes and comments, the loss list names each reference left out, and their chains go at most `OfficeLimits.MaxRecursionDepth` deep.
- Saving a document as HTML wrote what stood in a text box again for each box around it, so text and pictures in nested boxes were repeated, and each further level doubled the time and the output: a 1 KB file could use up memory. Each text box and picture is now written once. A shape with a text box in it no longer takes a picture, its size or its alternate text from inside the box.
- On threads with less than about 256 KB of stack, some documents that used to work are now refused with `OfficeLimitException`.
- Appending, splitting, inserting and duplicating now follow at most `OfficeLimits.MaxRecursionDepth` (256) styles based on or naming each other, or parts below one another, and `.doc` tables and chart categories nest at most that deep.
- Recalculating on a thread with little stack can give a formula of thousands of operators `#VALUE!` or keep its stored value, with a defect; redaction then does not report `Verified`.
- Small OpenDocument files (`.odt`, `.ods`, `.odp`) could use up memory or run for minutes through repeat counts, merged spans and `text:s` runs of spaces. All three are now bounded by `OfficeLimits.MaxAllocationBytes` (at the default, about 8 million copies of a repeated spreadsheet cell and 16 million spaces per file) and a text table by 16,384 columns; a file past that ends in `OfficeLimitException` with its place.
- Recalculating a small workbook with many large spills or array formulas could use up memory. One recalculation now fills at most one array or spill cell per 128 bytes of `OfficeLimits.MaxAllocationBytes` (8,388,608 at the default); a formula past that shows `#VALUE!` with a `calc.limit-exceeded` defect, and redaction does not report `Verified`.
- A huge start number of an automatic bullet in a presentation (rendering), or of a list level in a document (redaction), made labels of millions of letters. A bullet now starts at 32,767 at most, as the schema allows, and such a label is at most 1,000 letters.
- A chart whose series claim millions of points each could use up memory when rendered. The series of one chart now share 4,000,000 points; a chart past that is drawn without the rest, with the note `chart.points-cut`.
- Nested loops over one text in a template ran for minutes. The text is no longer copied at every pass, and the sheets of a workbook or the stories of a document share a total of 4,000,000 passes (or `MaxIterations` where that is higher).
- RTF: `OfficeLimits.MaxRecursionDepth` now takes effect. A file whose groups nest deeper is refused with `OfficeLimitException` instead of being read in part, a lower limit than 16 counts, and a higher one counts up to 1000. A redaction of a file that holds such RTF is not reported as verified.

### Sanitising and inspection

All of these are in 1.0.0 to 1.0.3.

- **Visible form controls of a sheet (buttons, check boxes, lists and the like) were removed as hidden shapes**, because Excel marks their drawing shapes as hidden. They now stay. A control that is really hidden is listed as kept. If you sanitised a workbook with form controls, sanitise it again from the original.
- Hidden rows and columns that run through a table or PivotTable, including ones of zero height or width and the cells beside the table, stay hidden and are listed as kept, with the sheet and range.
- An XML part that is not well-formed and of a kind no category reads stayed without being named. Every such part is now a kept item, and inspection names it.
- A part named only by a relationship of an unknown type stayed without being named, as did one labelled only as general XML where its kind is recognised by the label. Both are now kept items, and inspection names them.
- These stayed although their category read as removed or as nothing found, and are now removed: session ids in styles; the user name on a PivotTable cache; files a sheet is published to; headers of macro and dialog sheets, their drawing pictures, chart print headers, and headers holding only a symbol; collapsed marks outside the main text; cells without a position in hidden columns; validation and format rules of cleared cells kept in the extension list; note text left in a drawing; hidden legacy shapes and hidden shapes on charts; the frame and fallback picture of an add-in.
- These stayed without being named, and are now listed as kept: digital signatures; users of protected ranges; XML maps, sheet custom properties and smart tags; ink in legacy shapes; co-authoring conflict marks; hidden rows that a chart or PivotTable cache copies, hidden rows of macro and dialog sheets and rows or columns hidden by default; strings that could not be matched to cleared cells; off-slide shapes inside a group and pictures of off-slide placeholders.
- A hidden sheet is now kept when a newer kind of chart or a PivotTable source naming one of its tables still copies from it.
- Inspection: external addresses of other kinds than before, embedded packages stored elsewhere than usual, and imports into headers are now reported.

### Redaction

- **In 1.0.0 to 1.0.3 a workbook could be reported `Verified` although a formula in it could rebuild the removed text,** because the calculation or reading of that formula was cut short by a limit, such as a deep `LAMBDA` recursion, a very large intermediate array or deeply nested parentheses. Such a formula is now reported as unchecked, with its place, and the file is not `Verified`. If you relied on `Verified` for a workbook that may hold such formulas, redact the original again.
- The report now says `redaction.region-short-values` whenever a region removed a value of one or two characters, also when the same characters stand inside a longer text.
- With regions only, each picture, sound and video is listed as `redaction.not-read` with its place, as with matches.
- Text in the extra fields of a zip entry is removed. Only the zip64 sizes are kept.
- The guide said text of five or more characters counts anywhere after a region removed it; it is six or more.

### Workbooks and documents in the older formats

- XLS, DOC and PPT: 1.0.0 to 1.0.3 could convert a file saved by Office with a broken list of sheet or part names in its document properties, and Excel then did not open the converted workbook. Convert such files again from the original. Lists that do not agree are now left out and named in the loss report.
- XLS: a sheet saved without printer settings was converted with a print scale the file does not define (such as 290%). The scale is now left at its default, as the paper size and orientation already were.
- Text boxes and other drawn shapes with text in `.xls` workbooks were dropped on conversion without an entry in the loss list. They are now kept, with their text, position, size, character formatting, fill, line, alignment and rotation, when saved as `.xlsx`, `.xlsb` or `.xls`. A damaged text record is reported as `biff.text-object-damaged`.
- Shapes with text inside a group of an `.xls` workbook were lost. Groups that hold text or pictures now stay groups when saved as `.xlsx`, `.xlsb` or `.xls`; their pictures are kept in `.xlsx` and `.xlsb` (`.xls` output holds no pictures, as before, and the loss list says so). A shape whose text follows a cell keeps that link. A hyperlink on a shape is not carried and is named in the loss list. Loss entries name the shape, and name the macro a kept object ran and a drop-down form control.
- In `.xls` workbooks saved by Excel with many drawn objects, the objects after the first few were lost without an entry, and pictures could be lost when the picture store was large. A drawing that holds fewer shapes than it counts is now reported as `biff.drawing-shapes-missing` and in the loss list.
- Drawn objects of an `.xls` workbook that are not carried (shapes without text, lines, groups that hold nothing else, WordArt, form controls) are all named in the loss list with their sheet and anchor cell, including on sheets that also hold pictures.
- Saving a workbook with text boxes as `.xls` keeps them, and saving as `.xls` or `.ods` names every other drawn shape with its sheet and anchor cell.

## [1.0.3] - 2026-12-23

**Redact again from the original any file you redacted with 1.0.0, 1.0.1 or 1.0.2.** In those versions the text could stay in the file, even when the report said `Verified`.

### Redaction

- Fixed: text could stay in redacted Word, Excel and PowerPoint files, and in files converted from older or OpenDocument formats, where it is shown by something other than plain adjacent characters (tracked changes, hidden or alternate text, formulas, fields, number formats, symbols, list labels, capitals, pictures, embedded or included files), and in places a region did not reach (table column names, filter values, pivot caches, diagrams, charts). These are now removed or reported.
- New: a second, independent check reads the written file before the report says `Verified`. `Verified` now has a stated meaning: the removed text appears nowhere in the saved file, copies in headers, notes, comments, properties and caches included, and every part could be read. `docs/redaction.md` gives the exact sentence. Text inside ordinary pictures, audio and video is not read; the report lists them.
- Changed: more files are not `Verified` than before, and the report names the place each time. This is so when the text a region removed also stands elsewhere, in ordinary body text too and in any letter case (`redaction.region-copy`; add the text as a match to remove it); when a region takes out content that can't be read, such as an embedded object; when the file holds something that can't be read, such as a macro project, an embedded object of an unknown kind or a thumbnail; and when a region names nothing or removes nothing. To get a macro-enabled file `Verified`, remove its macros first.
- Not covered: the same fact in another form, such as a date written differently or a number spelled out. Search for each form you want removed.
- Fixed: many redacted files did not open in Word or Excel. A mark is no longer written where only a number, date, type name or identifier can stand, or where names must differ. A chart point that held the text is removed, matched axis limits and numeric formatting rules are removed, and pivot fields and items, table columns and cell styles get distinct names such as `REDACTEDA`. In formulas a matched number is replaced whole by such a name, a number format that holds a match becomes `General`, and a pivot table grouped by matched numbers or dates is removed, leaving its cells. See "Places that cannot hold a mark" in `docs/redaction.md`.
- Fixed: a match that spells a word or number of the file format, such as `inline`, `center` or a run of digits, rewrote cell types, positions, cell references or built-in names and damaged the file.
- Changed: a plain-text search treats straight and curly quotes and apostrophes, ordinary and no-break spaces, and ordinary and no-break hyphens as the same, and ignores soft hyphens, so it can remove more than before. The report names each such difference (`redaction.typographic-variant`). Regular expressions are matched exactly, as before.
- Changed: a formula is judged by its results, calculated and stored. One that can't be calculated is judged by the result it has stored (`redaction.formula-not-calculated`); without one, the report is not `Verified`.
- Changed: redaction takes longer than in 1.0.2, because it reads the text in every way a reader could show it and then checks the written file.

### Links and markup from documents

- Fixed: HTML, Markdown, SVG and PDF output could carry a link with a scheme such as `javascript:` from a document. Only `http`, `https`, `mailto`, `tel`, `ftp`, relative addresses and network paths are kept (`file` too, except in the HTML of a document, which already refused it). `ftps:` links are written as plain text.
- Fixed: a document could put markup or a script link into HTML output through a font name, and into Markdown output through a link address, a table cell, code, a footnote, front matter, or text following a bare web address. Such text now stays text.
- Fixed: text of a document, workbook or presentation could become a formula in Markdown readers with TeX math. Where a paragraph, heading, cell or note holds two or more `$`, those in its text are written `\$` (so `$5 and $10` is too); a single `$` is unchanged. `[1] Smith` at the start of a line is written `&#91;1] Smith` where a `\]` follows it.
- Fixed: in Markdown output, a line break followed by a line such as `-|-` could make a table that broke a code span open. Text after a line break that starts with spaces and then `#`, `-`, a number or `=` is no longer read as a heading or a list.
- Changed: SVG pictures are no longer embedded in HTML as `data:` addresses; an image sink still receives them.
- Changed: some Markdown is spelled differently and reads the same. A character reference in an address is written with `&amp;`; bars and backticks are escaped in links and tables; front matter values that look like a tag or a link are quoted; a bare web address that runs into an escape, or holds two `$`, is written so that it isn't linked; an unsafe address or a code block in a footnote goes on the lines below its label.

### Sanitising and inspection

- Fixed: sanitising could leave content behind and report it as removed, or say nothing about it: text hidden through styles, off-slide shapes on layouts and masters, text on the notes and handout masters, hidden shapes inside Word groups, headers in custom sheet views, and what removed content had referred to.
- Changed: sanitising always removes footnotes, endnotes and comments that nothing refers to, and charts, diagrams, headers, drawings, tables, sheets and slides that nothing names, whichever categories are selected. The report counts them.
- Changed: reports name what isn't checked, such as XML comments and binary parts. Rows and columns of zero height or width count as hidden. A package that stores parts in pieces is refused (`OfficeUnsupportedException`, nothing written) instead of being damaged.
- Changed: Markdown output of a workbook or presentation leaves out hidden sheets and hidden slides with their notes; earlier versions wrote them. The other slides keep their numbers.

### Workbooks that Excel did not open or showed wrongly

Workbooks written by 1.0.0, 1.0.1 or 1.0.2 with one of these faults are not repaired by opening and saving them. Make them again.

- XLSX: newer functions such as `XLOOKUP`, `IFS`, `TEXTJOIN` or `STDEV.S` showed `#NAME?` when the formula was given without Excel's internal prefix, and a workbook with `FILTER` or `SORT` given that way did not open. They are now stored as Excel stores them, as are the names of `LET` and `LAMBDA` parameters, functions passed by name (`GROUPBY(…, SUM)`), `@`, `#` and trim references (`A1.:B2`). `Cell.Formula` still returns the text as given.
- XLSX: `[@Column]`, `[@]` and `Table[@Column]` showed `#REF!`.
- XLSX: a formula inside another cell's array formula or data table made a workbook Excel could not open. Entering an array or table over formulas now replaces them, a copied array formula gets its own range, and saving a formula placed inside one throws `OfficeUnsupportedException`.
- XLSX and XLSB: a table that had been given a totals row made a workbook Excel could not open.
- XLSX and XLSB: a solid fill in a conditional format or table style did not show. In XLSB, neither did its number format, double underline, superscript or subscript. When read, such a fill has its colour as both `Foreground` and `Background`.
- XLS and XLSB: Excel closed without a message on an array formula over cells the sheet did not otherwise hold.
- XLS: formulas could give `#VALUE!`, because references were written in the wrong form, and an array formula whose first cell holds text made a file Excel could not open. Superscript and subscript in a conditional format were lost.
- XLSB: a file with `CHOOSE`, `IFERROR`, `PY` or a reference to a table (`Sales[Qty]`) did not open; array formulas could give wrong results, text in their cells was written as a number, and defined names that refer to a table were read as `#REF!`. `PY` is written as its value (`loss.xlsb-formula-python`) unless the workbook holds its script part.
- XLS and XLSB: `SUM(A2#)`, a newer function inside another (`SUM(SEQUENCE(3))`), functions passed by name, and formulas that intersect, unite or build a range could give a wrong result, `#VALUE!` or `#NAME?`. In XLS, a cell whose formula the format can't hold keeps its value, and the loss list names it.
- XLS and XLSB: a data validation or conditional format Excel can't hold there (a union, an intersection, an array constant, a structured reference, most references to other sheets) made a file Excel could not open. It is now left out and reported.

### Calculation

- Fixed: formulas that make text longer than a cell holds (32,767 characters) do what Excel does. `&` and `CONCATENATE` keep the first 32,767 characters; `CONCAT` and `TEXTJOIN` give `#CALC!`. In template expressions `&` keeps all of the text, up to `MaxAllocationBytes`.
- Fixed: `Workbook.EvaluateFormula` of a formula over a range threw `IndexOutOfRangeException` on a workbook that had not been recalculated.

### Files that took too long or too much memory

- Fixed: `&` could build ever longer strings until memory ran out, and an array formula or data table over a very large part of a sheet used gigabytes. A range past the allocation limit is reported as `calc.limit-exceeded` and left unfilled.
- Fixed: a Word paragraph with very many runs, field characters, bookmarks or cross-references took time growing with the square of their number.
- Fixed: an OpenDocument spreadsheet whose repeat counts expand past the limits raises `OfficeLimitException` at once.
- Fixed: a very long run of text raised `ArgumentException` from PDF and image output. A paragraph too long for `MaxAllocationBytes` (about four million characters by default) raises `OfficeLimitException`.
- Fixed: `MaxRecordSize` was not applied to XLS records, and a limit met inside a compressed part escaped as the archive library's exception. Both are now `OfficeLimitException`.

### Command-line tool and saving

- Fixed: `extract a.docx -o a.docx` replaced the document with its plain text. An output that is the input file, also by another path or through a symbolic link, is now refused. Only `recalc` and `sanitize` may rewrite their input, and only in the same format.
- Fixed: `render --pages` was ignored for PDF output and every page was written. It is now a usage error; `--pages all` is accepted. Other options that had no effect are usage errors too.
- Fixed: a missing input or directory, an unknown output extension or a denied write could end the tool with a stack trace, and a failed `render` could leave a partly written file. Each now prints an `error:` line and leaves no partial output.
- Changed: saving a file that was opened with a password still writes it without one, and `ExportLoss` now says so (`loss.password-protection`).

## [1.0.2] - 2026-12-22

### Fixed

- Spreadsheets: removing or replacing the formula on the first cell of a shared formula (Excel's way of storing a filled-down formula) lost the formulas of the other cells and saved a damaged file. This happened with `Cell.Formula` and `Cell.FormulaDetail`, `Cell.Clear`, `SheetRange.Clear` and `SheetRange.Merge`, table header writes, pivot refresh and region redaction. The other cells now keep their formulas.
- Copying formula records (`FormulaDetail`) between cells or sheets could give a sheet two owners of one shared formula, or cells pointing to none. The copies are now stored so that each cell keeps its own formula.
- A formula put inside a dynamic array's spill range now stops the spill instead of being saved inside it.
- Trim references (`A1.:B2`, `A1:.B2`, `A1.:.B2`) were misread. They are now read, moved and written as they are spelled; they are not calculated, and the cell keeps its stored value.
- `Cell.SetDynamicArrayFormula` stored the parameter names of `LET` and `LAMBDA` without the prefix Excel requires, so Excel could not open the formula.
- A quoted reference into another workbook, such as `'[1]My Sheet'!A1`, was taken for a sheet of this workbook.
- A table column name with an escaped quote lost both quotes when looked up.
- Formulas with 64 nested functions, which Excel allows, were refused.
- Copying a sheet turned spill formulas into legacy array formulas and dropped the input cells of data tables.
- Spreadsheet templates that add rows or columns left the input cells and range of a data table behind, and could give the wrong formulas to shared formulas on other sheets that point into the expanded sheet.
- Typed schema views (`RecursiveAI.OneDocument.Schema`): some `Add…` and `GetOrAdd…` members put the new element where the schema does not allow it, so the file failed validation. This affected chart data labels, chartex dimensions and text data, math run properties, ink actions, shape text boxes, a few Word elements that hold VML, and tables with range markup.
- Presentations: deleting a slide that another slide, a notes page, a layout or the outline view linked to left a relationship to the missing slide, so the saved file was damaged. The links are now removed with the slide and their text and shapes stay. This also applies to `ExtractSlides`, `SplitEvery` and slide templates, which delete slides.

### Changed

- Saving an Excel file (XLSX, XLSB, XLS; `Save`, `SaveAs`, `CommitChanges`) now throws `OfficeUnsupportedException`, and writes nothing, for a shared formula cell without its first cell (never given, or removed while its text could not be read), where earlier versions wrote a damaged file.
- Expanding a template throws `OfficeUnsupportedException` for a shared formula whose text cannot be read, where earlier versions copied it unmoved.
- Deleting a slide can throw `OfficeLimitException`, and change nothing, when a part that links to the slide is over one of the reader's limits; earlier versions deleted the slide and left that part pointing at it.

## [1.0.1] - 2026-12-21

### Fixed

- `Cell.SetDate` on a cell whose number format is not a date allocated about 4.8 KB per call, because every call rebuilt the cell's whole style to add the date format. The style sheet now remembers which cell format a given format plus number format leads to, so setting dates down a column allocates about what setting numbers does. Setting `SheetRange.NumberFormat` uses the same shortcut. The cell formats, number formats and saved files are the same as before.
- Saving a package allocated over 1 MB per zip entry inside RecursiveAI.OneArchive; it now references OneArchive 1.2.1, which fixes that.

## [1.0.0] - 2026-11-06

**Read, write, calculate, template and render Word, Excel and PowerPoint documents (OOXML, legacy binary, RTF, ODF) in pure .NET. Not affiliated with Microsoft.**

First release. OneDocument is a clean-room document processor for `net10.0` on the .NET base class library and other Recursive AI libraries; it is NativeAOT-, trim- and browser-WebAssembly-friendly.

Highlights:

- Lossless models (`Document`, `Workbook`, `Presentation`) over the file's own markup: parts you do not edit are written back byte-identical, and edits keep unknown markup in order.
- Formats: OOXML (Transitional, Strict, macro-enabled, templates, Flat OPC), XLSB, BIFF8 XLS, RTF, CSV/TSV, ODF and flat ODF are read and written; DOC, PPT, BIFF2 to BIFF5 and the 2003 XML formats are read; HTML and Markdown are imported and exported; encrypted files open with a password.
- A calculation engine with Excel's semantics (dynamic arrays and spill, `LET`/`LAMBDA`, structured and 3D references, iterative calculation, data tables, Goal Seek, pivot refresh, multi-threaded recalculation) and Excel's number-format language as a shared service.
- One template engine across Word, Excel and PowerPoint files, plus mail merge and content-control binding.
- Rendering to tagged PDF (PDF/UA-1, PDF/A-2a), PNG, JPEG, TIFF, WebP and SVG, with a public layout tree.
- Operations: merge, append, split, find and replace, revisions, field and table-of-contents update, protection, inspect and sanitise, true redaction verified by re-extraction, accessibility checking, VBA read, extract and remove.
- Generated, zero-copy typed views over every pinned ECMA-376 and Microsoft extension schema (`RecursiveAI.OneDocument.Schema`).
- The `onedocument` tool: `detect`, `extract`, `recalc`, `template`, `render`, `convert`, `inspect`, `sanitize`.

Known limitations (the support table in the [README](README.md) has the numbers and every gap):

- `RecursiveAI.OneDocument.Cryptography` (signatures, Agile OOXML and ODF encryption on write) has no content yet and is not in `RecursiveAI.OneDocument.All`; it follows in a 1.x release.
- Browser WebAssembly has no `Aes` or MD5: opening Agile or Standard encrypted OOXML and RC4-MD5 files there raises `OfficeUnsupportedException`.
- Formula text is en-US and invariant only; localized function names are not supported.
- DOC and PPT are read-only. XOR-obfuscated BIFF8 workbooks are unconfirmed against Excel.
- Agreement with the Accessibility Checker and with some Document Inspector categories could not be measured (Office has no automation for them).
- PDF/A-2a output fails one veraPDF rule in some files (a private-use character without `ActualText`).
- There is no forward cursor for ODS (it reads through the model).

### Details

- Tagged output gains the structure roles `Note` (footnote and endnote bodies; `Div` under PDF/UA-1 until the PDF writer writes `/ID` on `Note`), `Reference` (note marks and the result of `REF`, `PAGEREF` and `NOTEREF` fields), `TOC` and `TOCI` (paragraphs in the `TOC1` to `TOC9` styles) and `Formula` (equations), and artifacts carry their kind (header, footer, watermark, repeated table header row, line numbers, note separators). SVG pages size their scopes from layer bounds.
- `Presentation` reports conversion the way `Document` does: `ImportLoss` (PowerPoint 97-2003 and OpenDocument sources) and `SourceFormat`; `Workbook` and `Presentation` report `ExportLoss` for every lossy export, Markdown included.
- Forward cursors for binary workbooks. `XlsStreamReader` and `XlsSheetCursor` read `.xls` files (BIFF8, and BIFF2 to BIFF5) row by row from the file without building the workbook: cached formula results, shared strings, dates through the number-format service and the 1900 and 1904 date systems, password-protected files decrypted as the model path does. `XlsbStreamReader` and `XlsbSheetCursor` (already present) now build each shared string once and read records faster. All three cursors have the same members, `Spreadsheet.Read<T>`, `Spreadsheet.ReadRows` and `Office.ExtractText` read `.xls` and `.xlsb` through them, and `Office.ExtractText` now supports `.xls` (BIFF2 to BIFF8) and `.xlsb` without building the model. Part streams of a compound file can seek. New defect codes `xls.stream-row-order` and `xls.stream-cell-order`; fuzz targets `xlscursor` and `xlsbcursor`. See `docs/spreadsheets-streaming.md`.

- Page export (`PageExporter`, `PageExportOptions`, `PageSelection`, `PageImageFormat`): every page, or a chosen range, of a document, workbook or presentation as PNG, JPEG, TIFF (one multi-page file), WebP or SVG, at a dpi or a pixel size, through OneRender's image backend and OneImage's encoders; `SaveAs` and `Office.Convert` pick the format by extension. `RecursiveAI.OneDocument.Rendering.Svg.SvgWriter` writes a display list as SVG 1.1 (gradients, clips, groups with blend modes, filters, one-layer masks, images, borders, shadows, glyph runs as text or outlines, semantic tags as roles, labels and links; what SVG cannot express is embedded as an image by a caller-supplied rasterizer); it depends only on OneRender's display-list types. `onedocument render` takes the new formats, `--pages`, `--dpi`, `--width`, `--height`, `--quality` and `--svg-glyphs`. See `docs/rendering-export.md`.

- Fixes found while hardening. A default password (`VelvetSweatshop`, PowerPoint's read-only password) is tried only when the caller gives none, never after a wrong one. RC4 CryptoAPI files whose header clears `fDocProps` keep their document properties in an `EncryptedSummary` stream, which the XLS, DOC and PPT readers now decrypt (`BinaryRc4Encryption.TryReadEncryptedSummary`). `InMemoryPackage.WriteTo`/`SaveAs` write an Open Packaging Conventions zip that opens again (it wrote a private listing that did not). XLSB sheets no longer put the elements after the hyperlinks inside `hyperlinks`. `Document.TextBoxes` no longer serves a cached box whose content was replaced, and a box met through a link chain keeps its alternate copy. The command-line tool prints no dangling "at" for a defect without a location. Schema validation of written files treats two known gaps between the Transitional schemas and what Excel and PowerPoint write (`xml:space` on the spreadsheet `t`, the integer `a:buSzPct`) as such, in `tools/validate`. The tool defaults for oracle and cache locations are now `~/.onedocument`. See `docs/contracts.md` for how formats get registered.

- Find and replace and protection. `Document.Find`/`Replace`, `Workbook.Find`/`Replace` and `Presentation.Find`/`Replace` search the text a reader sees (documents across runs, hyperlinks, bookmarks, field results, content controls and other authors' insertions; workbook cells with rich text kept and formulas replaced only when the new text parses; presentation paragraphs across runs) with literal, whole-word, case and regular-expression modes (`SearchOptions`, `TextSearch`; timeout from `OfficeLimits.RegexMatchTimeoutMilliseconds`, linear-time engine where the pattern allows), keep the formatting of the first matched run, and return a `ReplaceReport` of located replacements and issues; documents can replace as tracked `w:del`/`w:ins`. Protection is read, set, verified and removed with the hashes the formats define (`PasswordVerifier`, SHA-512 by default, seeded salt; Word 2007 and Excel 16-bit hashes read): `Document.Protection`, `WriteProtection` and editing exceptions, `Worksheet.Protection` with protected ranges, `Workbook.Protection` and `FileSharing`, `Presentation.Protection`. Deleting text right after an anchored drawing, text box or note reference as a tracked change no longer deletes the object. See `docs/operations-find-replace.md` and `docs/protection.md`; `tools/FindReplaceProbe` checks replacement over a directory.

- True redaction: `OfficeFile.Redact` and `Office.Redact` remove literal or regular-expression matches (across runs, in field codes and results, comments, notes, headers, text boxes, alt text, link targets, names, properties, custom XML, chart caches and embedded chart workbooks, SmartArt, speaker notes, layouts, shared strings, formulas and cached values, pivot caches and external-link caches) and regions (paragraphs, cell ranges, shapes, slides) from all three kinds, write a new OOXML file (legacy and other inputs are redacted through the hub), then re-open it and search every entry, decompressed, for survivors; `RedactionReport` lists what was removed, what could not be (typed gaps) and whether the output verified. See `docs/redaction.md`.

- Inspect and sanitise (`RecursiveAI.OneDocument.Inspection`, `docs/sanitize.md`): `Office.Inspect(path)` reports the hidden data and personal information of a document, workbook or presentation by category (comments, revisions, properties, personal information, custom XML, headers and footers, hidden text, hidden and off-slide shapes, hidden rows, columns, sheets and slides, notes, ink, macros, external links, add-ins, thumbnails and more) with counts and locations; `Office.Sanitize(input, output)` and `Sanitizer` remove the categories the caller selects into a new file, report what was removed and what stays and why, inspect the written file again and refuse to write it if a removed category is not empty. Legacy and RTF files are inspected and sanitised through the hub and written as OOXML. CLI: `onedocument inspect` and `onedocument sanitize`.

- Markdown read and write: `RecursiveAI.OneDocument.Documents.Markdown` has a CommonMark 0.31.2 parser with the GitHub Flavored Markdown extensions (tables, task lists, strike-through, extended autolinks, footnotes) whose time is linear in the input and whose nesting follows `OfficeLimits.MaxRecursionDepth`; all 652 CommonMark examples and the 28 GFM extension examples pass. `Document.OpenMarkdown`, `ParseMarkdown`, `Document.Open(path, OfficeFormat.Markdown)`, `Office.Open(path, OfficeFormat.Markdown)` and `Office.Convert` from a `.md` name read Markdown into the document model (headings, lists with start numbers, quotes, code, tables with alignment, links, footnotes, front matter as properties; pictures from `data:` addresses or an opt-in `MarkdownImportOptions.ImageResolver`); `Document.ToMarkdown`, `WriteMarkdown` and `SaveAs("x.md")` write GFM, with `MarkdownExportOptions.ImageSink` for pictures; `Document.ImportLoss` and `ExportLoss` list what did not map. `Workbook.ToMarkdown` writes a table per sheet with displayed values and `Presentation.ToMarkdown` a section per slide with its notes. The template `markdown` tag now uses the same parser. See `docs/markdown.md`; new defect codes `markdown.*`; fuzz targets `markdown` and `markdownparse`.

- HTML import and export: `Document.FromHtml` and `Document.Open` (by content) read a page with OneHtml's parser and cascade into the word-processing hub (computed styles to paragraph and character formatting and to named styles, headings, nested and numbered lists, tables with spans, header rows, widths, borders and shading, links and anchors, data-URI pictures, preformatted text, quotes, rules, page-break CSS, direction and language). The import is sanitised by default: scripts, event handlers, script-capable link targets, forms, frames, objects and external images never reach the model, and each is a `LossReport` item and an `html.dropped` defect; `HtmlImportOptions` carries the one switch that keeps inert text and an image resolver. `Document.ToHtml`, `SaveAsHtml` and `SaveAs("x.html")` write a self-contained HTML5 page or fragment (styles as classes, lists, tables, linked end notes, pictures as data URIs or through a caller's sink); `Workbook.ToHtml` and `Presentation.ToHtml` write tables and per-slide sections. The template engine's `html` tag now runs on the same importer. See `docs/html.md`.

- VBA projects as data (`RecursiveAI.OneDocument.Vba`, `docs/vba.md`): `VbaProject.Open` finds the project in any OOXML package, a DOC (`Macros`), an XLS (`_VBA_PROJECT_CUR`) or a PPT and lists its modules with kind and source text, references, project information, protection (`CMG`/`DPB`/`GC` reported, never opened), signature streams (located, not verified) and a p-code flag ("source and p-code may disagree"); modules export as `.bas`/`.cls`/`.frm`. `VbaRemoval.Remove` writes a copy without the project (DOCM to DOCX, XLSM to XLSX, PPTM to PPTX and the template and slide-show kinds; DOC, XLS and PPT stay in their format) and returns a report of what was removed and what was left; `Document`, `Workbook` and `Presentation` have `GetVbaProject()` and `RemoveVbaProject()`. Nothing is run and the p-code is never decoded. `vba.*` defects are in `docs/defects.md`. Saving a Word macro-enabled template now writes the content type Word uses (`macroEnabledTemplate`).

- RTF 1.9.1 read and write: `RecursiveAI.OneDocument.Rtf` (core) has the tokenizer, a lossless group tree (`RtfTree`), `RtfWriter`, the `rtf.*` defects and the mail-body layer (RTF to HTML and text, HTML and text encapsulation, compressed RTF); `.Documents` converts RTF to and from the word-processing model. `Document.Open` finds RTF by content, `SaveAs("x.rtf")`, `Office.ExtractText` and `Office.Convert` work in both directions, `Document.ImportLoss` and `ExportLoss` list what each direction could not carry, and RTF saved without an edit keeps its bytes. See `docs/rtf.md`.

- Legacy Excel workbooks (`RecursiveAI.OneDocument.Spreadsheets.Biff`): `Workbook.Open`, `Office.Open`, `Office.ExtractText` and `Office.Convert` read BIFF2 to BIFF8 files (a `Workbook` or `Book` stream in a compound file, or a bare BIFF stream) into the spreadsheet hub: cells, cached formula results, shared, array and data-table formulas, styles, names, merges, rows and columns, views, hyperlinks, comments, data validation, conditional formats, page setup, protection and pictures. `BiffRecordSet` keeps every record; `PtgDecoder`/`PtgEncoder` turn formula tokens into the public formula tree and back; `XlsConverter` and `Workbook.ImportLoss` report what the hub cannot carry. Encrypted files raise the encrypted exception. New defect codes `biff.*`; fuzz targets `xls` and `ptg`; `tools/XlsProbe` reads a directory of files. See `docs/xls.md`.

- Office 2003 XML: `Document.Open`, `Workbook.Open`, `Office.Open`, `Office.ExtractText` and `Office.Convert` read Word 2003 XML (WordprocessingML 2003: styles, lists, sections with headers and footers, tables, fields, hyperlinks, bookmarks, footnotes and endnotes, comments, tracked insertions and deletions, pictures and text boxes, properties) and Excel 2003 XML (SpreadsheetML 2003: sheets with index gaps, spans and merges, every data type and rich text, R1C1 formulas through the public formula AST, array formulas, styles with inheritance, names, comments, hyperlinks, conditional formats, data validation, panes and page setup, properties) by converting them into the DOCX and XLSX hubs; `Document.ImportLoss` and `Workbook.ImportLoss` list what did not map, and repairs are `wml2003.*` and `sml2003.*` defects. `WordMl2003` and `SpreadsheetMl2003` are the entry points. Reading only. See `docs/xml-2003.md`.

- SmartArt in rendering: `RecursiveAI.OneDocument.Rendering.SmartArt` paints diagram frames in Word, PowerPoint and Excel drawings (`DrawingContext.DiagramPainter`, `DiagramHost.CreatePainter`). The drawing Office stores with a diagram is painted as ordinary shapes with their text; when it is missing or stale, or on request (`DiagramRegeneration`), the layout definition of ECMA-376 Part 1 §21.4 is run against the data model (`lin`, `snake`, `cycle`, `pyra`, `composite`, `hierRoot`/`hierChild`, `conn`, `sp`, `tx`; constraints, `forEach`/`choose` over the axes, colour and style definitions, text fitting) and its shapes are painted the same way. `DiagramHost.Find`, `Generate` and `ReadStored` inspect diagrams. See `docs/smartart.md`. Slides and worksheet drawings install the same painter, so a diagram without a usable stored drawing is regenerated there too (`PresentationRenderOptions.Diagrams`, `SheetRenderOptions.Diagrams`).

- Word binary files (DOC) are read: `RecursiveAI.OneDocument.Doc.Binary` (`DocFile`, `DocFib`, `PieceTable`, `PropertyRuns`, `Prl`, `SprmReader`, `DocReader`, `DocStyleSheet`, `DocLists`, `DocTextExtractor`) reads Word 97 to 2013 files, fast-saved files and Word 6.0/95 files, and `Document.Open`, `Office.Open`, `Office.Convert` and `Office.ExtractText` accept them by content. A DOC is converted into the WordprocessingML model (text, character, paragraph, table and section formatting, styles, lists, fields, bookmarks, notes, comments, headers and footers, tracked changes, inline and floating pictures); `Document.SourceFormat` and `Document.ImportLoss` say what it was and what the model could not hold. Text extraction reads the piece table without building the model. Encrypted files raise `OfficeEncryptedException`. Reading only. See `docs/doc.md`; new defect codes `doc.*`.

- PowerPoint 97-2003 files (`.ppt`): `Presentation.Open`, `Office.Open`, `Office.ExtractText` and `Office.Convert` read them. `RecursiveAI.OneDocument.Ppt.Binary` reads the `Current User` and `PowerPoint Document` streams at record level (user-edit chain and persist directory with the last edit winning, masters, slides, notes, handout, text and style runs, rulers, fields, comments, hyperlinks, transitions) and converts them to PresentationML with a loss report (`Presentation.ImportLoss`, also defects with record offsets); encrypted files raise the encryption exception. `RecursiveAI.OneDocument.OfficeArt` is the shared record-level reader for the drawing layer (records, shapes and groups, property tables, the BLIP store and pictures). `FormatSniffer` classifies compound files with a damaged allocation table by retrying in recovery mode. See `docs/ppt.md` and `docs/officeart.md`.

- Fields in layout: page-dependent fields (`PAGE`, `NUMPAGES`, `SECTIONPAGES`, `SECTION`, `PAGEREF`, `NOTEREF`, `REF`, `STYLEREF`, `SEQ`) are computed from the pages in headers, footers and the body, with the `\*`, `\#` and `\@` switches; table of contents, index and table of authorities are built (`TOC`, `INDEX`/`XE`, `TOA`/`TA`, `TC`) in a private copy of the document, and layout runs again with the facts of the pass before until they settle (`LayoutOptions.MaxFieldPasses`, `LayoutDocument.FieldPasses`, note `layout.fields-unsettled`). `LayoutOptions.UpdateFields` (and `w:updateFields` in a file) also computes dates, document properties, `IF`, `=` (on the calc engine, with table references), `SYMBOL` and `QUOTE`; `LayoutOptions.Clock` supplies `DATE` and `TIME`. See `docs/layout-fields.md`.

- Footnotes and endnotes in layout: reference marks numbered per `footnotePr`/`endnotePr` (format, start, restart each section or page, custom marks), footnotes at the bottom of their page or column (or beneath the text) behind the separator, notes taking space from the body, the reference-line rule, long notes split with the continuation separator and notice, endnotes at the end of the section or document; `LayoutPage.NoteBlocks`, `LayoutNoteBlock`, `LayoutNoteRole`. See `docs/layout.md`.

- Equations (Office Math): `RecursiveAI.OneDocument.Equations` reads every OMML object into a typed tree (`OmmlReader`, `MathNode`, `MathSettings` for `m:mathPr`) and writes UnicodeMath-style linear text (`MathLinearizer`), which `Office.ExtractText` now returns for equations in Word and PowerPoint text. Rendering lays them out with the font's OpenType `MATH` table (`MathLayouter`, `MathTable`; Noto Sans Math stands in for Cambria Math) inline and as display math with justification and breaking at operators, paints them in the layout (`LayoutRunKind.Math`, `LayoutRun.Math`) and tags each as a figure with the linear text as alternative text. See `docs/math-layout.md`.

- Spreadsheet print rendering (`RecursiveAI.OneDocument.Rendering.Spreadsheets`): `WorkbookRenderer` lays out and paints worksheets as Excel prints them (print areas and titles, paper, margins, scale and fit-to-page, manual and automatic breaks, page order, centring, hidden rows and columns, headers and footers with their codes, gridlines and headings), with cell text from the number-format service (`####`, fill, colours), alignment, indent, wrap, shrink, rotation, overflow, merges, fonts, fills, all border styles, rich text and conditional formats (rule formats, colour scales, data bars with negative axis, icon sets as vector paths); tagged as tables; drawing anchors resolved to page boxes for the drawing and chart painters. `Workbook.SaveAs("x.pdf")` and `Office.Convert("in.xlsx", "out.pdf")` write PDF and PNG. Hub additions: `Worksheet.LayoutMarkup`, `Worksheet.TryGetSharedStringIndex`, `SharedStringTable.GetItemXml`, `Workbook.EvaluateFormula`. See `docs/spreadsheet-rendering.md`.
- Rendering presentations (`PresentationRenderer`, `PresentationRenderOptions`): slides compose their background, master and layout graphics and own shapes in z-order with placeholder inheritance of position, geometry, fill, line and text style; text bodies are laid out by OneDocument's own text layout (insets, anchors, vertical text, columns, wrap none, rotation and upright, levels 1 to 9, bullets and automatic numbers with restarts, indents, tab stops, line and paragraph spacing, justification, bidirectional text, fields, hyperlinks), with autofit as stored, computed in PowerPoint's steps, or by resizing the shape; tables with table styles, merged cells, borders and margins; charts, saved SmartArt drawings and object previews; hidden slides skipped unless asked; notes pages and handouts; tagged PDF (headings, lists, tables, figures with alternative text, artifacts) and PNG; equations in slide text laid out inline; `Office.Convert("deck.pptx", "deck.pdf")`, `presentation.SaveAs` and `onedocument render` for documents, workbooks and presentations. The shape painter gained hooks for placeholders, frames and tags, and `DrawBackground`. See `docs/presentation-rendering.md`; the generated decks in `testdata/slides` are inputs for the PowerPoint layout differential.

- Metafiles in rendering: `PictureHook` and `MetafilePainter` draw embedded EMF, EMF+ and WMF pictures as vector content in the display list (paths, strokes, hatch, pattern, gradient and texture brushes, clips, bitmaps, gradients, text and EMF+ strings as glyph runs), sniffing the bytes when the media type is missing; pictures the display list cannot express (raster operations, triangle gradients, union clips) are drawn as one bitmap, with defects naming the reason. OneImage packages move to 1.11.0-preview.2. See `docs/metafiles.md`.

- Rendering (`RecursiveAI.OneDocument.Rendering`): the text-layout core for paragraphs and lines (shaping through OneFont, UAX #14 breaking, tabs and leaders, indents, alignment and justification, bidirectional lines, Word line heights, list labels, borders and shading, widow/orphan, keep-with-next, keep-lines, page breaks over a single column per section), a public layout tree (`LayoutDocument` > pages > paragraphs > lines > runs with positions and text ranges), a font provider with Office-to-open-font substitution notes and embedded-font de-obfuscation, and painting into OneRender's display list with semantic tags. `Document.SaveAs` writes `.pdf` (tagged; PDF/UA-1 and PDF/A profiles) and `.png`; `Office.Convert` and the `onedocument render`/`convert` commands use it. Tables, headers and footers, columns, floating objects, notes and fields are reported as `layout.*` notes and come later. See `docs/layout.md`. `render.failed` is the new defect code for output failures.

- Calculation of what-if features: iterative calculation (`calcPr iterate`, `iterateCount`, `iterateDelta`; `Workbook.SetIterativeCalculation`), data tables (one- and two-variable, calculated in an overlay so the grid is never touched), `Workbook.GoalSeek`, external links (`Workbook.ExternalLinks`; references read the file's cached values, or live workbooks through an opt-in `IExternalWorkbookResolver`, with refreshed values saved back), and `WEBSERVICE`/`FILTERXML` through an opt-in `IWebServiceResolver`. Nothing is opened or fetched unless the caller supplies a resolver.

- Word mail merge: `Document.MailMerge` (`MERGEFIELD` with `\b`, `\f`, `\#`, `\@`, `\*`, `IF`, `NEXT`, `NEXTIF`, `SKIPIF`, `MERGEREC`, `MERGESEQ`, `SET`, `ASK`, `FILLIN`, `REF`; a document per record or all records in one with section breaks; the `mailMerge` connection is removed and never opened). See `docs/mail-merge.md`.
- Content-control data binding: `Document.BindContentControls`, `RefreshContentControls`, `PushContentControls` for text, rich text, date, check box, drop-down, combo box and repeating sections; the binding XPath subset now covers `//`, `.`, `..`, `last()`, comparisons, `name()` and string functions.


- The `Office` statics work with no registration call: each kind package compiles a module initializer into the referencing C# project (no reflection; NativeAOT and trimming keep only the referenced kinds). `Register` stays public and may be called any number of times; `OneDocumentAutoRegister=false` opts out.
- Text boxes as block containers: `Document.TextBoxes()`, `BlockContainer.TextBoxes()`, `Paragraph.TextBoxes()`, `TextBox` (DrawingML and VML, the copy in `mc:Fallback` kept equal on commit, linked chains), and `Document.WrapParagraph`. Tracked changes and edits work on their paragraphs.
- Document properties: `Document.Properties` with core, extended and custom properties (`RecursiveAI.OneDocument.Properties`), created on first write, untouched when not edited, no clock reads.
- List labels for every story as Word counts them: `NumberingDefinitions.LabelStories()`; `DocumentText.ListLabels` now covers headers, footers, notes, comments and text boxes.
- The presentation hub (`RecursiveAI.OneDocument.Presentations`): `Presentation` over PPTX, PPTM, POTX, PPSX and Flat OPC (Transitional and Strict) with masters, layouts, slides, notes, shapes, text, tables and comments; placeholder inheritance from master to slide; add, delete, duplicate and move slides, text and table-cell edits. Generated PresentationML and PowerPoint-extension views in `.Schema`.
- The presentation template binder (`PresentationTemplate.Render`/`Validate` in `RecursiveAI.OneDocument.Presentations.Templating`): tags in shapes, placeholders, groups, table cells and notes bind across split runs; blocks repeat paragraphs, table rows, shapes or whole slides (cloned with their notes) by where their tags stand or by `scope=`; a shape holding only a false block is removed; `{% image %}` replaces a shape with a picture keeping its geometry; hyperlink targets bind per copy. A 23-template golden corpus lives under `testdata/templates/pptx`. See `docs/templating-pptx.md`.
- The document template binder (`Template.Render`/`Template.Validate` in the core package, `RecursiveAI.OneDocument.Documents.Templating`, CLI `onedocument template`): tags in every story bind across runs; `for`/`if` blocks repeat paragraphs, table rows, tables and sections with list numbering, bookmark, comment, note, picture and paragraph ids kept unique; `{% image %}`, `link()`, `{% html %}` and `{% markdown %}` insert pictures, hyperlinks and formatted content. See `docs/templating-docx.md`.
- Fixed: a package whose main part is typed only by a `Default` content type for `xml` is recognised and opens.
- The workbook template binder carries more than cells: chart series references and cached points, pivot cache sources (`refreshOnLoad`), conditional-format and validation rule formulas, copies of a sheet block with their tables, conditional formats, validations, page setup, comments and drawings; tags in comments, header and footer strings and text boxes; `{% image %}` pictures anchored at their cell; and `XlsxTemplateBinder.Validate`. Table columns take the rendered header text. New defect `template.image-invalid`.

### Foundations

- The word-processing hub: styles with inheritance, numbering and list labels, tables with a logical cell model and edits, sections, headers and footers, fields, footnotes and endnotes, comments with replies, revisions (read, accept, reject, author) and content controls with custom XML bindings.
- Generated typed views of the WordprocessingML elements over the markup tree (`RecursiveAI.OneDocument.Schema`).
- OOXML text extraction for documents, workbooks and presentations, with located, normalized text.
- OPC packages on zip and Flat OPC with untouched parts copied raw; compound-file access.
- A span-based UTF-8 XML tokenizer and writer, and a lazy, lossless markup tree.
- The `onedocument` tool (`detect`, `extract`).
- `Document` on the word-processing hub: `Open` (sniffs content), `Create`, atomic `Save`, `SaveAs` by extension or format (DOCX, DOCM, DOTX, DOTM, Flat OPC), `Paragraphs`, `Tables`, `Paragraph.SetText`, `Body.AddParagraph`; `DocumentFormats.Register`.
- Core contracts: byte sources, resource limits, typed defects and exceptions, content-based format identification, the format registry, the part/package abstraction with atomic save, and the shared base of the document types.
