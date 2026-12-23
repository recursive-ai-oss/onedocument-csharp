# Spreadsheets: the workbook hub and the cell store

`RecursiveAI.OneDocument.Spreadsheets` holds the SpreadsheetML hub: `Workbook`, `Worksheet`, `Cell`, the cell store and the shared string table. This note states what they do; the XML documentation on each type gives the details. Defect codes are in `defects.md` (prefix `xlsx.`).

A binary workbook (XLSB) is shown through the same model; `xlsb.md` says how, and what it keeps.

## What is read, when

`Workbook.Open` (path, stream or `IByteSource`) identifies the content (never the extension), opens the package, and reads the content types, the package relationships, the workbook part and its relationships. Nothing else.

| Part | Read when |
|---|---|
| the workbook part | open (it holds the sheet list) |
| a worksheet part | the first use of that sheet's `Store`, a cell or its row, column or merge data |
| the shared string table | a string cell is read as text, or a string is set |
| styles, theme | when `Workbook.Styles`, a colour or `Cell.FormattedText` is first used |
| tables | when `Worksheet.Tables` is first enumerated |
| drawings, pivots, calc chain, … | never; they stay as stored |

A chart sheet, dialog sheet or macro sheet is listed (`Worksheet.Kind`) and never opened. Opening never recalculates.

## The round-trip contract

- A part nobody edited is copied by the package as stored (the raw zip entry), so a workbook opened and saved without edits has every part byte-identical. Reading a sheet does not edit it.
- A sheet is **edited** when its store was changed (a value, style, formula, row property, a removed cell), when its columns or merged cells were set, or when `Worksheet.Rewrite()` forces it. An edited sheet is written from the store; everything else changes nothing else.
- In an edited sheet every element around `sheetData` stays where it was, in order, with its prefixes, `mc:Ignorable`, `extLst`, `x14ac:` attributes and unknown elements: the bytes before and after `sheetData` are kept, and the few elements the model edits (`dimension`, `cols`, `mergeCells`) are changed in a small markup tree built from those bytes. Unknown attributes on rows, cells and formulas and unknown children of rows and cells are kept in side tables and written back unchanged.
- What an edited sheet does **not** keep exactly: the `spans` hint on rows is dropped (it is derived; Excel rebuilds it); attribute order on a cell is `r`, `s`, `t`, then the unknown ones; a cell's children are written in the order `f`, `v`/`is`, unknown; numbers are written in the shortest form that reads back to the same double; a self-closed `<sheetData/>` becomes an element with content when rows exist. Values, types, styles, formulas, row and column properties and merges read back equal (checked over the corpus; see the unit report).
- A sheet that cannot be read (ill-formed XML, wrong root) raises a typed `OfficeFormatException` when it is first touched; it is never replaced by an empty sheet on save, because it stays an untouched part.

### What one cell edit changes

An edit changes the part of its sheet, and the following, only when required:

- **`xl/sharedStrings.xml`** when a string is set (new entries are appended; stored entries, rich text and phonetic runs are not rewritten; `uniqueCount` is exact, `count` is advisory).
- **`xl/workbook.xml`** when a formula is set: `calcPr` gets `fullCalcOnLoad="1"` (created if absent; left alone when calculation is manual), so Excel recalculates on load. Nothing is calculated here.
- **`xl/calcChain.xml`** (removed, with its relationship and content-type override) when a formula was removed or replaced, a formula cell was cleared, or the sheet list changed: Excel reports a damaged file for a chain that lists a cell without a formula or a sheet that is gone, and rebuilds the chain itself. Adding a formula needs no change to the chain.
- `[Content_Types].xml` and `_rels` follow part additions and removals.

## The cell store

`CellStore` (per sheet) keeps used cells only. Rows are sparse and sorted; each row keeps its cells as parallel arrays sorted by column ("struct of arrays"): a `ushort` column, a kind byte, an 8-byte payload, a 4-byte style index, and, in rows that hold formulas, a 4-byte index into the sheet's interned formula records. That is 15 bytes per cell (19 with formulas) plus about 250 bytes per row, with no object per cell. Lookup is two binary searches; iteration by row is a linear scan of dense arrays; iteration by column visits each row once (`EnumerateColumn`).

| Kind byte | Meaning |
|---|---|
| bits 0-2 | `CellValueKind`: empty, number, text, boolean, error |
| bit 3 | a formula is attached (the value is its cached result) |
| bit 4 | the text is an ISO 8601 date (`t="d"`), written back as such |

### Allocation

The store itself allocates nothing per cell: a row is five parallel arrays (columns, kinds, values, styles, formula indices), so a cell costs about 15 bytes (19 with a formula). `Cell` is a class and `sheet["B2"]` makes a transient handle for convenience; iteration (`EnumerateRows`, `EnumerateColumn`, `CellRowView.ValueAt`/`CopyValues`) uses only structs and allocates nothing, which a test asserts. Parsing a sheet allocates about one extra byte per live byte (rows' arrays grow by doubling), not per-cell objects. A saved sheet is built in memory before it replaces the part, so one sheet part larger than about 2 GB of XML cannot be written until the streaming writer exists.

### The value representation

`CellValue` is a 16-byte value type: a kind, a double (numbers; 0 or 1 for booleans) and an int. Reading a cell allocates nothing. The calculation layer builds its array value model on it.

- **Number**: the double. Dates stay numbers (the 1900/1904 rules are another layer's).
- **Boolean**: 1.0 or 0.0.
- **Error**: a `CellError` number (`#NULL!` … `#BUSY!`). An error text the table does not know reads as `CellError.Unknown` and keeps its text in the sheet pool.
- **Text**: a handle, not a string. A non-negative handle is an index into the shared string table; a negative handle is the complement of an index into the sheet's own string pool (inline strings, text results of formulas, ISO dates). `Worksheet.GetText(value)` or `Cell.Text` resolves it. Handles are valid for the workbook they came from.
- **Formula**: kept as text with its kind (`Normal`, `Shared`, `Array`, `DataTable`), its range and shared index, and the other attributes of `f` as written. The cells of a shared formula that are not its anchor have empty text and the shared index; translating the anchor's text for them is the formula layer's job. Identical records are interned, so a shared formula costs one record per `si`.

Text goes through ST_Xstring: `_x000D_` style escapes are decoded on read and written for characters XML cannot carry (and for text that looks like an escape).

### Row and column data

Row properties are in the store (`Worksheet.GetRow(n)`: height, hidden, outline level, collapsed, style); column runs (`Worksheet.Columns`, `SetColumns`), merged ranges (`MergedCells`, `Merge`, `Unmerge`), the declared dimension and frozen panes are read from the markup around `sheetData`. Writing the column and merge lists replaces those elements at their schema position; the `dimension` of an edited sheet is set to the used range when the part had one.

### Formulas that reach over several cells

Shared formulas, array formulas and data tables tie cells together (ECMA-376 Part 1 §18.3.1.40). An edit of one cell leaves every other cell computing what it did:

- **Shared formulas.** Replacing or removing the master's formula gives every other cell of the group its own ordinary formula first; cached values stay. A new master text on the same or a larger range redefines the group. Editing another member leaves the group as it is. A shared record copied to a cell outside its group is stored as an ordinary formula (a member's record is translated to where it lands; a master's text is copied as it is). Members may be given before their master. A second group given under an index already in use is stored as ordinary formulas. Setting a value never removes a formula.
- **Array formulas and data tables.** Values written inside the range are only cached results: the formula stays and calculation overwrites them. Clearing or replacing the formula on the first cell removes the array or table; the other cells keep their values. Giving a first cell a new array or table range replaces the formulas of the other cells in it, as Excel does. An array record taken from another cell (its range does not start at the cell it is given to) gets that cell as its range; a data-table record copied that way is kept (Excel opens it), and a one-cell one moves with the copy.
- **Dynamic arrays.** A formula put inside the spill range empties the spilled cells and leaves the dynamic formula on its own cell, which then reports `#SPILL!` when calculated. A copied sheet keeps its dynamic arrays.
- **Templates** that add rows or columns move the ranges and the input cells of data tables with the cells.

A shared formula cell whose master is missing (never given, or removed while its text could not be read) cannot be stored in an Excel file. The edit is accepted, since a later one may supply the master; saving as XLSX, XLSB or XLS throws `OfficeUnsupportedException` naming the cell while it remains, and writes nothing. Cells as read from a file are not checked this way.

Excel cannot open a file with a formula inside another cell's array formula or data table. Such a formula is accepted in memory, since a later edit may remove it or the array; saving as XLSX then throws `OfficeUnsupportedException` naming the cell and the range that holds it, and writes nothing. XLSB refuses it inside an array (a data table is stored as values there), and XLS writes the cell as part of the array or table. A file that already holds one opens, and saves unchanged when untouched; its sheet is not checked unless the formula is set again or the sheet is copied.

### Formulas as Excel stores them

Excel shows one text and stores another. XLSX output (and the macro-enabled, template, add-in, Flat OPC and streaming forms) writes the stored one, in cells, defined names, conditional formats, data validation and table columns:

| Typed | Written |
|---|---|
| `XLOOKUP(…)`, `IFS(…)`, `STDEV.S(…)` and the other newer functions | `_xlfn.XLOOKUP(…)`, … |
| `FILTER(…)`, `SORT(…)` | `_xlfn._xlws.FILTER(…)`, `_xlfn._xlws.SORT(…)` |
| `LET(x,1,x)`, `LAMBDA(x,x)` | `_xlfn.LET(_xlpm.x,1,_xlpm.x)`, `_xlfn.LAMBDA(_xlpm.x,_xlpm.x)` |
| `GROUPBY(a,b,SUM)`, `BYROW(a,SUM)` | `…(a,b,_xleta.SUM)`, `…(a,_xleta.SUM)` |
| `[@x]`, `[@]`, `Table1[@x]` | `Table1[[#This Row],[x]]`, `Table1[#This Row]` |
| `A1#`, `@A1:A3` | `_xlfn.ANCHORARRAY(A1)`, `_xlfn.SINGLE(A1:A3)` |

Without a table name, `[@…]` takes the display name of the table around the cell, of the table whose column or totals formula it is, or of the one table around every cell of a conditional format or validation; elsewhere, defined names and the streaming writer included, the text is kept. The list of newer functions is `FutureFunctions`. The workbook in memory keeps the text as given; a file opened again reads the stored form. A formula that already has its prefixes is written as it is, and so are a user's own functions and text that cannot be parsed. A formula that a file held when it was opened is not renamed, even without a prefix, because it may call a function of the user's own that has the name of a newer one; trim references and `[@…]` are rewritten all the same, since Excel cannot read them in a file.

A function that returns several values (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`) given through `Cell.Formula` stays an ordinary one-cell formula, which Excel shows with `@` and which takes one value from the result. Use `Cell.SetDynamicArrayFormula` to let it spill.

### Trim references

SpreadsheetML files hold `A1.:B2`, `A1:.B2` and `A1.:.B2` as calls of `_xlfn._TRO_LEADING`, `_xlfn._TRO_TRAILING` and `_xlfn._TRO_ALL` around the plain range; Excel cannot open a file with the `:.` operator in a formula. XLSX output writes that form in every part that was edited, while the workbook in memory keeps the text as given. A file that holds the function form reads as written (it is not turned back into the operator), and calculation keeps the stored value of a formula that uses it, directly or through a defined name.

A save after any formula was replaced or removed drops the calculation chain, which Excel rebuilds.

## Sheets

`Workbook.Sheets` lists the sheets in order (`Name`, `State`, `Kind`, `SheetId`). `Add`, `Insert`, `Remove`, `Move` and `Worksheet.Rename` edit the sheet list. They keep each existing `sheet` element exactly as written, remap `localSheetId` of defined names and the active tab, remove names scoped to a removed sheet (and an emptied `definedNames`), and remove a deleted sheet's part and the parts only it uses (drawings, tables, comments). **Renaming does not rewrite formulas, defined names or chart references that mention the old name; that belongs to the formula layer.** A workbook keeps at least one visible sheet. `Workbook.Create()` writes the same bytes on every run.

## Saving

`Save()` is the package's atomic replace (temp file and rename). `SaveAs(path)` picks the format by extension (`.xml` is Flat OPC); `SaveAs(stream, format)` writes XLSX, XLSM, XLTX, XLTM, XLAM or Flat OPC. Changing between the zip formats changes the main part's content type only; saving a workbook that holds a macro project as XLSX or XLTX is refused (`OfficeUnsupportedException`). The workbook's own `Format` does not change.

## Measured

Bytes per cell, load time and lazy open on the generated stress workbooks (1M rows by 20 columns, 133 MB, 20,000,020 cells with styles, strings and 4M formulas): 37.2 retained bytes per cell (ClosedXML 0.105.1: 78.8, NPOI 2.7.6: 360.4); a full load takes about 9 s and a forced rewrite of the sheet about 8 s on a shared 32-core x64 host (indicative; method and the other sizes in `bench/README.md`). Opening reads 0.5 MB of the file (the zip directory, `[Content_Types].xml`, relationships and `workbook.xml`); the first sheet is read when it is touched, and the string table is not read until a string cell is. Peak working set for the load and rewrite of the stress file is 2.6 GB, mostly the XML of the one saved sheet built in memory.

## Limits

`MaxFormulaLength` bounds a formula (read and set); `MaxRecordCount` bounds the cells of a sheet and the entries of the string table; `MaxXmlDepth` and the other XML limits apply to every part; a row may not hold more than 2^20 cells before the duplicates are resolved. The sheet reader streams the part: memory is the store, not the XML.

## Known limits of this layer

- Styles are indices on the cell store; the style sheet, number formats, dates, tables, conditional formatting, data validation and defined names are in `spreadsheets-styles.md`.
- A UTF-16 sheet part is read and written as UTF-8 (the declaration is replaced).
- Adding a string looks for an equal string only among those added in the session.
