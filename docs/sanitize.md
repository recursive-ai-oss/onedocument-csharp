# Inspecting and sanitising: hidden data and personal information

`Office.Inspect(path)` reports what a file holds that a reader does not see; `Office.Sanitize(input, output)` removes it into a new file, inspects the written file again and refuses to write it if a removed category is not empty. That check covers what inspection can see; what it does not look into is named in the report's notes and, where it affects a category, as a kept item (see "Not checked"). `Inspector` and `Sanitizer` (namespace `RecursiveAI.OneDocument.Inspection`) take streams, an open package and the options. The categories follow the groups of Office's Document Inspector as Microsoft describes them in "Remove hidden data and personal information by inspecting documents, presentations, or workbooks" (support.microsoft.com, read 2026-11-05); the article is read as a list of categories, none of its text is reproduced.

```
onedocument inspect <file> [--json] [--password <p>]
onedocument sanitize <in> <out> [--all] [--keep <categories>] [--only <categories>] [--json] [--password <p>]
```

`--keep` and `--only` take comma-separated category names (`comments,hidden-sheets`). `--all` starts from every removable category instead of the defaults. Exit code 0 on success, 1 when the file cannot be processed or the result fails verification (nothing is written), 2 on a usage error. `sanitize` warns when the output name does not match the format written (a macro-free file named `.docm`, a converted `.doc` named `.doc`).

## What the operations promise

- **Inspect** never changes, runs or fetches anything. Every finding has a category, a location (part name, optionally `!` and a position inside it: a sheet and rows, a slide number, an element name), a description, a count, and for short values the value itself (an author, a property).
- **Sanitise** writes a new file (an atomic replace of `<out>`). Parts it does not touch keep their bytes; the ZIP container is written anew (see below); edited parts keep unknown elements, prefixes, `mc:AlternateContent` and `extLst` in order. Output is deterministic.
- **Verification.** The written bytes are opened again and inspected. Every selected category with no `NotRemovedItem` must be empty in them, or `SanitizeVerificationException` (`sanitize.verification-failed`) is thrown and the destination is not written. A category with kept items is `PartlyRemoved`, and each kept item has a code and a reason.
- **Report.** `SanitizeReport` lists, per category, the status (`Removed`, `NothingFound`, `PartlyRemoved`, `ReportOnly`, `NotSelected`), what was removed (location, description, count), what was kept and why (`sanitize.referenced`: something else uses it; `sanitize.unsupported-construct`; `sanitize.report-only`), the inspections before and after, the format written, and notes.
- **Other formats in.** Legacy binary, RTF and 2003 XML files are converted through the document model first and the report says so (`WasConverted`); sanitising writes OOXML (DOC to DOCX, XLS to XLSX, PPT to PPTX). A macro project in the original DOC, XLS or PPT is reported but is not carried into the conversion. An encrypted file is decrypted with the context's password and written unencrypted. Binary workbooks (XLSB) get the categories shared by every package only.
- **Nothing is executed.** Macros, OLE payloads and fields are read as data. No link is followed.

## Categories

"Office" is what the article says the Document Inspector does for that group. Defaults are what `Office.Sanitize` and `sanitize` remove without `--all`/`--only`.

| Category | Found | Removed by sanitising | Office | Default |
|---|---|---|---|---|
| `comments` | Word comments, extended/ids/extensible comment parts; workbook notes and threaded comments; presentation comments (classic and modern) and their author lists | Anchors in the content (`commentRangeStart/End`, `commentReference` runs), the parts and relationships. Workbook note boxes are taken out of the sheet's legacy drawing (form controls in it stay; the drawing goes with the last note). Text in note boxes of a sheet that has no comments part counts too | removes | yes |
| `revisions` | Word `ins`, `del`, `moveFrom/To` and the property-change records, by author; shared-workbook change history and user names; the co-authoring revision data of a presentation | Word: **accepted** through the document model (`docs/revisions.md`); workbook and presentation parts removed. Co-authoring conflict marks (`conflictIns`, `conflictDel`) are kept and listed | removes ("revision marks") | yes |
| `properties` | Core properties (title, creator, last modified by, dates, keywords, ...), extended properties (company, manager, template, hyperlink base, titles of parts), custom properties, Word document variables, comments on defined names and tables, scenario authors and comments, web-publishing file paths | The elements and attributes; custom properties part removed. Word data-binding links are reported under `custom-xml`: the last value stays as text. The files a sheet is published to (`webPublishItems`) are removed | removes | yes |
| `personal-information` | Person parts (names and sign-in ids), range permissions that name a user (kept, reported), printer settings, Word `rsid` editing-session ids, file-sharing user name, the stored absolute path of the last save | Removed; the page-setup reference to printer settings is dropped, the page setup stays. Also the user name on a PivotTable cache (`refreshedBy`, removed) and `w:rsid` elements of styles (removed). Kept and listed: digital signature parts and protected ranges whose permissions name users | removes (user name, printer path) | yes |
| `custom-xml` | Custom XML data parts (including document-management and server properties), Word content-control data bindings, inline `customXml` and `smartTag` wrappers | Parts, relationships, `dataBinding` elements and wrappers (PowerPoint tags are parts of this kind); the controls and wrapped content keep their text. A wrapper that declares its own namespaces stays (`sanitize.unsupported-construct`). Kept and listed: XML maps, custom properties of sheets and cell smart tags | removes | yes |
| `headers-footers` | Non-empty Word headers, footers and watermarks; sheet page-setup headers and footers and header pictures | References, parts, and the sheet elements. Headers holding only a symbol or imported content, those of macro and dialog sheets, `drawingHF` pictures and chart print headers are included | removes | yes |
| `hidden-text` | Word runs with `vanish`/`specVanish` (not inside a change record), runs hidden by their styles (below), the words of a list number whose level hides it, hidden paragraph marks. Tip: white text is listed in `Tips` only | Hidden runs removed; hidden marks shown. A hidden run holding a field character stays (`sanitize.unsupported-construct`) | removes | yes |
| `invisible-content` | Shapes, pictures and drawings with `hidden="1"` (slides, sheet drawings, Word drawings), Word VML shapes styled `visibility:hidden` | The shape (in a sheet, with its anchor) and relationships only it used; a shape an animation targets stays (`sanitize.referenced`). Hidden legacy (VML) shapes and hidden shapes drawn on charts are included. A legacy shape with others around it, a hidden sheet VML shape that is not a note, a hidden shape in a stored diagram drawing and an object of an unrecognised kind are kept and listed. A drawing shape that only stands for a sheet control, which Excel always marks hidden, is not one: the control is judged by its legacy shape, and a hidden one is kept and listed | removes | yes |
| `off-slide-content` | Top-level shapes of slides, layouts and masters lying wholly outside the slide (a rotated shape by the box it is drawn in; a placeholder without its own position by the one it inherits) | As above; a shape an animation targets stays. A placeholder on a layout or master keeps its box and loses its text. A shape wholly off the slide inside a group that reaches onto it (when it has text, a picture or a description), and the picture of an off-slide layout or master placeholder, are kept and listed | removes (not animated ones) | yes |
| `hidden-rows-columns` | Rows and columns with `hidden` | Cells in them are removed and the rows and columns are shown, so references stay valid; rows and columns that run through a table or PivotTable stay hidden with their contents, the cells beside the table included, and are listed as kept with the sheet and range (`sanitize.referenced`): delete them or their contents in a spreadsheet program, then sanitise again. A sheet where a shared formula starts in a cleared cell and continues in a kept one is kept (`sanitize.unsupported-construct`). Formulas elsewhere keep their cached values until recalculated. Also kept and listed: rows and columns whose cells a chart or PivotTable cache holds a copy of, those of macro and dialog sheets, and rows or columns hidden by the sheet default. When a shared-string index cannot be read, the unemptied strings are listed. Rules of cleared cells in the extension list are removed with them | removes (deletes; shows table and PivotTable ones) | yes |
| `hidden-sheets` | Hidden and very hidden sheets | The sheet with its drawings, comments and tables, names scoped to it, `calcChain` and the titles list in the extended properties; later names' sheet positions move up. Kept when a formula, name, chart, pivot source or hyperlink in another place refers to it, or to a table on it (`sanitize.referenced`). Chart references include the newer chart parts, and a PivotTable source that names a table counts | removes | yes |
| `hidden-names` | Hidden defined names other than the ones Excel hides (`_xl...`) | The name. Kept when a formula, rule or chart uses it | finds, cannot remove | no |
| `hidden-slides` | Slides with `show="0"` | The slide, its notes, its entry in the slide list, sections and custom shows. Kept when another slide links to it, and when every slide is hidden | not in the list | no |
| `speaker-notes` | Notes pages with text; text on the notes and handout masters outside the notes-body and slide-image placeholders | All notes pages, and that master text | removes (not pictures in notes) | yes |
| `ink` | Ink parts (`application/inkml+xml`) | The content-part element and the part. Ink written inside a legacy shape (`o:ink`) is kept and listed | removes | yes |
| `embedded-objects` | OLE objects and embedded packages | Not removed (one that nothing refers to is removed with the other orphaned content). Found by relationship too, wherever the part is stored | finds, cannot remove | report only |
| `macros` | A VBA project, XLM macro sheets | VBA through `VbaRemoval` (`docs/vba.md`); the main part is retyped to the macro-free format and `OutputFormat` says so. Macro sheets go like hidden sheets. A project that cannot be read because a limit is exceeded is kept and listed | finds, cannot remove | no (it changes the format) |
| `active-x` | ActiveX control parts | Not removed | finds, cannot remove | report only |
| `external-links` | Workbook links to other workbooks; linked pictures, objects, frames, sub-documents and media; mail-merge sources | Word mail-merge data sources (connection string, query, source file) in the settings. Workbook links are broken: formulas that read them become their last values, names that read them go, the link parts go. A mail-merge data source is taken out of the settings and the document is no longer bound to it. Kept when validation, conditional formatting or a chart still reads the other workbook. Linked pictures and objects stay (`sanitize.unsupported-construct`). Every external address other than a hyperlink or an attached template counts, such as a mail-merge header source, a chart's linked workbook or a PivotTable cache's source file | finds, cannot remove | no |
| `remote-templates` | The attached template of a Word document (file or URL) | Element and relationship | removes the template name | yes |
| `linked-content` | Word `INCLUDEPICTURE`, `INCLUDETEXT`, `LINK`, `DDE`, `DDEAUTO`, `IMPORT` fields | Not removed | not in the list | report only |
| `data-connections` | Workbook connections and query tables | Connections removed when no query table or PivotTable cache uses them | removes inactive ones | yes |
| `collapsed-headings` | Word `w15:collapsed` | The mark is removed, which expands the headings. In every story, styles included | removes | yes |
| `web-extensions` | Task-pane and content add-ins | Parts and relationships. The frame an add-in occupies on a slide, sheet or page is removed with the fallback picture of what it showed | removes | yes |
| `pivot-caches` | PivotTable, slicer and timeline caches | Not removed | finds, cannot remove | report only |
| `data-model` | The Power Pivot data model, Power Query in custom XML | Not removed (Power Query goes with `custom-xml`) | finds, cannot remove | report only |
| `thumbnails` | The package preview picture | Relationship and part | not in the list | yes |

`--only` with a report-only category records one `sanitize.report-only` item per finding.

## Hidden text through styles

A run's own `vanish` or `specVanish` setting wins. Otherwise the table style (its whole-table formatting and the conditional regions the cell is in, along `basedOn`), the paragraph style and the character style each say yes, no or nothing; the default style of a type applies when none is named; a reference to a style of the other type follows its `link`. `vanish` is a toggle (ECMA-376 Part 1 §17.7.3): the levels that set it combine by exclusive or, so two that hide leave the text visible. When no level sets it, the document defaults decide. The glossary document uses its own styles.

## Container and orphaned content

Whatever categories are chosen, sanitising also:

- writes the ZIP container anew, so comments, extra fields, entry times, bytes between or after entries, folders and stored items that are not parts are gone (also for `Document.Sanitize()` and its workbook and presentation equivalents, at the next save);
- removes relationships that nothing uses and that name an external address, or point by id at a picture, media, embedded file, hyperlink, imported chunk, template, chart, diagram (with its stored drawing), header, footer, sheet drawing, table, ink, slide tags, or a sheet or slide the workbook or presentation does not list; relationships found by their type (styles, theme, comments and the like) stay;
- removes footnotes, endnotes and comments that nothing in the text refers to, whether or not their category is selected;
- removes parts that no relationship reaches;
- empties shared strings that no cell uses.

## Packages stored in pieces

A package that stores a part in interleaved pieces (ECMA-376 Part 2 §7.2.4) is not sanitised (`OfficeUnsupportedException`, nothing written): the pieces are not reassembled.

## Not checked

- Binary parts (pictures and their metadata, media, embedded documents, fonts) and other non-XML parts are named in a note.
- In the ZIP container, inspection does not read what lies outside the parts; a note says so.
- Binary workbooks (XLSB): the sheet categories are kept items (`sanitize.not-checked`).
- Every XML part is read, of a known kind or not. One that is not well-formed makes every selected category a kept item (`sanitize.not-checked`) that names the part.
- A part that only a relationship of an unknown type leads to, and every part reached only through such a part, is not looked into. It too is a kept item of every selected category, and inspection names it in a note. Known types are those of ECMA-376 and of Office's extensions.
- The same applies to a part that its relationship calls comments, a header, a sheet, a slide or another kind that is recognised by content type, when the content type is only `application/xml` or `text/xml`.
- An external address under an unknown relationship type is an `external-links` finding. One that nothing in its part uses is removed with the other unused relationships.
- The prompt text of the notes-body placeholder on the notes and handout masters is not printed and is left; a note names it.
- Rows and columns hidden by default (`sheetFormatPr` `zeroHeight`, or a default row height or column width of 0) are reported and kept (`sanitize.unsupported-construct`).
- A chart's copy of a cell is found by comparing its cached values with the hidden cells its reference covers. A copy kept in another form, or reached through a defined name, is not found.
- XML comments, processing instructions and markup from other vocabularies are not checked; every report says so.

## Gaps and deviations

- **Hidden rows and columns are cleared, not deleted.** Deleting shifts every reference below and to the right; clearing keeps them. Results of formulas that depended on the cleared cells change at the next recalculation, not at sanitising.
- **Revisions are accepted.** Office's own behaviour on "Remove All" for revision marks is an open question for the Office run; both readings leave no revision.
- **Hidden-sheet and hidden-name removal is conservative:** anything that refers to them keeps them, where Office removes them and lets formulas change.
- **Not covered:** document versions (Word's pre-2007 versions have no OOXML form), email headers and routing slips (legacy), Excel surveys and Scenario Manager scenarios beyond their authors, filters, cube formula caches, text boxes' linked chains, hidden objects covered by other objects, text in white or tiny type, metadata inside embedded pictures (EXIF), and the contents of embedded documents.
- **Not read:** ODF files (a later stage of the ODF work adds them through the hub), and parts that are not well-formed XML (noted, and kept).
- Sheet shapes of a *hidden row or column* are not detected, as in Office.
- **Cleared cells and removed sheets** also lose their strings in the shared string table (emptied in place, so indexes hold), their hyperlinks, validation lists and conditional formats, and the calculation chain is dropped.
- **Kept items do not excuse leftovers.** After writing, a category with kept items is re-checked: every finding must be explained by a kept item, or verification fails.
- **Known gaps:** rows hidden by default (above, a skipped test in `SanitizeReviewTests`); shapes of a rotated group are judged by the group's box; the instruction of a complex field whose result is hidden stays (its field characters cannot be removed alone). A tracked change in a Word glossary document is found but kept. See `docs/sanitize-review.md`.

## Checking a category

Each row above is one function in `PackageInspection` (shared categories) or in the kind's provider (`WordInspectionProvider`, `ExcelInspectionProvider`, `PowerPointInspectionProvider`). A provider's `Inspect` and `Sanitize` run one code path, so what is found and what is removed cannot differ. `tools/InspectProbe` runs both over a directory and prints the counts and the typed failures. The generated test documents with every category present are in `tests/OneDocument.Cli.Tests/TortureFiles.cs`; `testdata/inspect/ORACLE-REQUEST.md` lists what to ask Office about them.
