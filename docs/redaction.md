# Redaction

> **Files redacted with 1.0.0, 1.0.1 or 1.0.2:** redact them again from the original. In those versions the text could stay in the file, even when the report said `Verified`.

Redaction removes content from the file, not only from the view. `OfficeFile.Redact(plan, path)` (and `Office.Redact(source, destination, plan)`) takes a `RedactionPlan` of **matches** (a literal or a regular expression) and **regions** (paragraphs, cell ranges, shapes, slides), writes a **new file**, re-opens it and searches every entry for what was removed. The source file is never changed, and `Redact` refuses an output path equal to the source path.

## What it does

1. **Stage.** The file is saved through its hub as OOXML in memory: its own format for DOCX/DOCM/DOTX/DOTM, XLSX/XLSM/XLTX/XLTM/XLAM, PPTX/PPTM/POTX/POTM/PPSX/PPSM/PPAM; for everything else (DOC, RTF, 2003 XML, XLS, XLSB, ODF, Flat OPC, PPT) the OOXML format of its kind (`RedactionReport.Converted` and `OutputFormat` say so). The original binary is never edited. Untouched OOXML parts keep their bytes through this step.
2. **Regions** (kind packages, `Redaction/*Regions.cs`) run first, then everything below.
3. **Matches** run over every part of the package and of each package embedded in it (embedded workbooks of charts, nested OLE packages), so no location is skipped for lack of a rule. Only edited nodes change; unedited bytes of an edited part, `mc:AlternateContent`, `extLst`, prefixes and order stay as they were. Parts nothing matched stay byte-identical.
4. **Verification** (on by default) re-opens the written zip and searches **every entry** (parts, `.rels`, `[Content_Types].xml`, entries that are not parts), see below. The report says `Verified`, or lists `Survivors` (location and match index, never the text) and, in `Gaps`, what could not be checked.

**`Verified` does not cover ordinary pictures, audio and video: text inside them is not read.** The report lists each as `redaction.not-read`.

## Matching

- Text is matched **as a reader sees it across runs**: for each paragraph (`w:p`, `a:p`), string item (`si`, `is`), cell note (`text`), phonetic run (`rPh`), vector (VML) text box and SVG `text` element, the text of its runs is joined in reading order (tab and break characters count as `\t`/`\n`; nested paragraphs such as text-box content are their own units). The first run of a match receives the mark and keeps its formatting, the covered characters are cut from the later runs. A match that starts or ends on a tab or break leaves that tab or break in place.
- **Every way a paragraph can be read is matched**, in any combination, and whatever a match covers in any of them is removed:
  - everything together (deleted, inserted and hidden text and every branch run on);
  - each tracked deletion, insertion and move (`w:del`, `w:ins`, `w:moveFrom`, `w:moveTo`) accepted or rejected, on its own;
  - hidden text (`w:vanish`, `w:specVanish`, `w:webHidden`) shown or not, whether set on the run, in a tracked earlier formatting, or by a paragraph, character or table style (also through `basedOn`) or the document defaults. A style that hides counts wherever it is referred to, even where direct formatting switches it off again, so this can remove more than any one view shows;
  - each `mc:Choice` and the `mc:Fallback` of alternate content, and content with or without an extension element a reader may not know;
  - ruby text and its base, together or each alone;
  - a paragraph run into the next one where its paragraph mark is inserted, deleted, moved or hidden (also across a table in between);
  - a list label (`w:lvlText` as numbered, then its tab, space or nothing) read into its paragraph, and the paragraph without it. The label itself is generated: where a match runs from the label into the text, the part in the text is removed; a match the numbering produces by itself is a survivor;
  - text shown in capitals (`w:caps`, `w:smallCaps`, DrawingML `cap`, directly or through styles) both as stored and as shown;
  - vector and SVG text that a class or style property could hide, both with and without it.

  Each unbroken stretch inside one alternative gets its own mark, so every view shows a mark where text was removed.
- **Literals are matched against every reading**, however many there are. **Regular expressions need each reading written out.** While a stretch of text has few independent alternatives (up to 12, within an overall budget), every mixture is tried. Beyond that, the views a reader can choose are tried: all changes accepted, all rejected and all shown, each with hidden text in and out, each alternate branch and unknown extension elements kept or dropped. This takes time in proportion to the document. Mixtures of accepted and rejected changes (or of different branches in different places) are then not tried: the report has `redaction.mixtures-not-tried` with the part, and `Verified` is not affected by it. Accepting or rejecting the changes first, or using a literal, avoids the gap. More than 8 branches of one alternative is `redaction.readings-unchecked` and `Verified` is false.
- **Characters stored in attributes** are read in their place: symbols (`w:sym`, `w16se:symEx`; a Wingdings or Webdings sign stands for a picture, a Symbol-font letter for the Greek letter it shows) and the delimiter, operator and accent characters of equations. A symbol of any other symbol-encoded font makes `Verified` false (`redaction.unchecked`).
- Header and footer strings are matched as written and also as shown, without their formatting codes (`&B`, `&12`, `&"Arial"`, `&KFF0000`, ...).
- Field codes (`w:instrText`) are matched as their own stream; the cached result runs are ordinary text.
- Drawing text whose font is Symbol is read as the Greek letters it shows. The numbers of auto-numbered slide paragraphs (`a:buAutoNum`) are read into their paragraph, as list labels are.
- Every other text node, attribute value (except namespace declarations, `r:`/`mc:` attributes, `xml:space`), comment and processing instruction in every XML part is matched on its own.
- Matches do not span paragraphs that every reader sees as separate, nor table cells, text boxes, shapes or parts.
- **A plain-text search does not tell typographic variants apart.** Straight and curly quotes and apostrophes are the same, so are ordinary and no-break spaces and ordinary and no-break hyphens, and soft hyphens are ignored: searching for `O'Brien` also removes `O’Brien`. The report names each difference it took, as `redaction.typographic-variant` (information; it does not affect `Verified`). The characters are: apostrophes U+0027, U+2018, U+2019, U+201A, U+201B, U+02BC; quotes U+0022, U+201C to U+201F; spaces U+0020, U+00A0, U+2007, U+202F; hyphens U+002D, U+2010, U+2011; soft hyphen U+00AD.
- **Otherwise matching is on the characters of the text.** Regular expressions are matched exactly as written (use `O['\u2019]Brien`). No search matches across other invisible characters such as a zero-width space, or another Unicode normalisation form while removing (the final check finds that form where the application has globalization data, and otherwise does not verify such a file), and dashes such as U+2013 are not hyphens. List each variant as its own match, or use a pattern. The comparison of a match folds case only when `ignoreCase` is set; what a region removed is always compared without case.
- **Encodings of a stored value are undone before matching:** SpreadsheetML `_xHHHH_` escapes in strings, names and captions; a text node or attribute value that is wholly base64 (the decoded bytes are searched for literals, and for patterns when they read as text; a match is overwritten with `X` in the bytes); percent-encoding in link targets, to any depth; XML character references and CDATA (the parser does this).
- Literals compare ordinally (`ignoreCase` → invariant, ordinal-ignore-case); patterns are .NET regular expressions with the limits' timeout (`OfficeLimitException` on timeout). Empty matches are ignored.
- Binary parts (embedded objects, macro projects, picture metadata): a literal is searched as UTF-8, UTF-16LE, UTF-16BE (font name tables, PDF strings) and Latin-1 bytes; patterns run over printable runs of four characters or more (ASCII, UTF-16LE and UTF-16BE). The hit is overwritten in place with `X` (the part keeps its length and structure) and counted as `binary-overwrite`. In pictures patterns apply only in runs of eight or more characters and to matches of six or more characters, because compressed pixels look like text by chance; literals always apply.

## Format values

What the format writes for itself is never rewritten, because changing it damages the file and no reader is shown it: cell and field types, choices (`w:jc w:val="center"`), positions, sizes and counts, hexadecimal revision identifiers, GUIDs, cell references, language tags, geometry, built-in names (`_xlnm.` names, built-in table styles, program identifiers), and the references and function names inside formulas. Which values these are comes from the schema types (`tools/redaction-values/generate.py`). A value counts only when it has the form its type gives it, so text put where a number belongs is redacted. Cell values, cached pivot values, axis limits and custom properties are content, whatever their type: a number or date in a custom property becomes a text value, and a document date or an optional date attribute that loses a part is removed.

## Marks

`RedactionOptions.Mark` (default `█`): one character is repeated once per removed character (`HideLength` makes it a fixed `HiddenLength`, default 8); a longer string replaces the span as written. In places where a name must stay a valid identifier (bookmark, defined-name, sheet and table names, field codes, formulas and defined-name text, validation and conditional-format formulas, hyperlink and link targets) the mark is `REDACTED` plus a letter code, the same for the same removed text, so references inside the file stay consistent. Where a font shows other characters than are stored (Symbol), or a setting shows them in capitals, what a match does not cover keeps its stored form; in the Symbol font the mark itself shows as an empty box. The `█` mark renders as a black box; no other redaction formatting is applied (the mark keeps the first run's formatting).

SpreadsheetML: a number or formula result that matches becomes a string (`t="str"` when the cell has a formula, otherwise an inline string); shared-string cells are handled in the string table, so the string itself is replaced (not only the cell's reference); a pivot cache number that matches becomes a string item.

Relationships: the target of an external relationship (hyperlinks, linked files, external-link paths) is matched raw and percent-decoded; a match is replaced with the identifier mark (percent-encoded where needed).

## Places that cannot hold a mark

Some places take only one kind of value, or names that differ from each other. A file with a mark there does not open, so the value goes, or the smallest element that may be left out goes with it. The removed text never stays behind.

- **Formulas** (cells, names, rules, charts, tables, calculated fields). What is left has to be a formula. A number that a match touches goes whole and an identifier mark stands in its place (`0.25` becomes `REDACTEDA`, so the formula gives `#NAME?` when calculated; in an array constant the mark is a text, `{1,"REDACTEDA"}`). Text stays inside its quotes or brackets, and references, built-in function names, error values and operators are not rewritten.
- **Number formats** that hold a match become `General`: the values show unformatted.
- **Chart numbers.** A point of a number cache (classic charts and chartex) whose value matches is removed: the chart shows a gap there. A fixed axis minimum or maximum that matches is removed, so the axis scales itself. Text caches get the mark as usual.
- **Pivot tables.** Field names, data-field names, item names, pivot-table names and the formulas of calculated fields get identifier marks (`REDACTEDA`, `REDACTEDB`, ...), a different one for each removed text, so names stay distinct and the places that refer to them agree. The header cells of the source range are given the field names. A number or date in the pivot cache that matches becomes a missing value in the records, or a text item of its own where the pivot table refers to it by position; the field's type flags and limits are updated. A calculated-field formula left referring to nothing becomes `TRUE`. Refresh the pivot table afterwards.
- **Grouped pivot fields.** A field grouped by number or date ranges needs those numbers or dates. Where a match took one, or a limit of the grouping, the pivot table is removed with its cache and its slicers (`region-part` in the report). Its cells stay, showing what they showed, redacted.
- **Table columns, cell styles, slicers and query fields** are names too and get identifier marks; a table's header cells are written to say its column names (`REDACTEDA`, not a black box).
- **Sheet names** that the marks make longer than 31 characters are replaced by one shorter identifier mark, in formulas as well.
- **Rules with a numeric threshold** (colour scales, data bars, icon sets) that matches are removed; a top-ten or date filter that matches is removed from its column.
- **Change history** of a shared workbook is removed whole when a date it requires matches; a modern slide comment whose required date matches is removed.

Type names such as `xsi:type="dcterms:W3CDTF"`, the identifiers of bound content controls and web add-ins, and add-in pane sizes are Format values and stay.

## Regions

| Region | Kind | Effect |
|---|---|---|
| `ParagraphRegion(first, last)` | document | Counted from zero over every `w:p` below `w:body` in document order (tables, text boxes and structured-document-tag paragraphs included). A paragraph keeps `w:pPr` and gets one run with the mark. Comments (the `w:comment` content, replaced by the mark), footnotes and endnotes referenced from it are blanked; pictures, charts, embedded objects and hyperlink targets only it used are removed with their parts and relationships. |
| `CellRangeRegion(sheet, range)` | workbook | Cells in the range lose value, formula and type and keep their style. Shared strings that only these cells used are blanked. Notes (legacy and threaded comments, with their legacy drawing shapes), hyperlinks and pictures/charts anchored in the range are removed; a chart that draws from the range keeps no cached values and no embedded workbook. |
| `ShapeRegion(slide, name or id)` | presentation | The shape, picture, table, chart or group is removed with its alt text; unused media/chart/embedding parts go; the slide's animations are removed when they name a removed shape. |
| `SlideRegion(slide)` | presentation | The slide is removed with its notes, comments and every part only it used; the slide id lists in sections and custom shows are updated and the title lists in the extended properties are dropped. |

A removed slide takes the hyperlinks other slides have to it (`region-link`): the link element and its relationship go, because a slide that something links to would otherwise stay in the file whole. A reference from anything else keeps the slide and is reported as `redaction.region-failed`.

**Copies of a region's text.** A region removes by position, not by text. After the regions and the matches have run, the text a region took out (paragraphs, cell strings, text nodes of six or more characters) is looked for in what remains, and every part that still holds it is reported as `redaction.region-copy`: a table of contents entry, a cross-reference result, a cached formula result, a chart cache. Nothing is removed for it, because the same words elsewhere may be innocent; add the text as a match to remove it. The final check, below, decides whether such a copy changes `Verified`.

A region that does not fit the kind of file or finds nothing is a gap (`redaction.region-not-applicable`, `redaction.region-failed`), never a silent no-op. A part is removed with a region only when it was reachable before and is not after; parts that were already unreachable are left alone.

## Verification

**`Verified` means: the redacted text (a literal match, or what a region removed), compared after evening out letter case (for a literal match only where the search ignores case; for what a region removed always), kinds of spaces, quotes and hyphens, and composed and decomposed accented characters, appears in no part of the saved file, copies in headers, notes, comments, properties and caches included, and every part that could not be read makes the file not `Verified`; a regular expression is matched exactly as written.**

What that sentence does not cover:

- **Ordinary pictures, audio and video are not read.** Words shown in a picture or spoken in a recording are not found.
- **The same fact in another form is not promised:** a date written another way, a number spelled out, or what the formula bar or a properties dialog shows. A cell formatted `d mmmm yyyy` shows `12 March 1985` while the formula bar shows `3/12/1985`, and a search for `3/12/1985` does not find it; the same holds for a custom property of date type. Remove such a cell with a region, or list each form as a match.
- **A region over a number or date whose format we cannot reproduce** (the number formats listed under The final check) is not `Verified`, because copies of what it showed cannot be looked for.
- **What a region removed is compared without letter case,** whatever its length: `JOHN SMITH` in a header is a copy of a removed `John Smith`. Text of six or more characters counts anywhere, also inside other text. Text of three to five characters counts where it stands as whole words, so `Yes` is not found in `Yesterday` (attributes that only name or set something count only when they are exactly the value). Values of one or two characters are too common to judge: `redaction.region-short-values` lists that they were not, and `Verified` is not affected.

A copy of a region's text that stands elsewhere, in ordinary body text too, is listed as `redaction.region-copy` and the file is not `Verified`. It is not removed: add the text as a match. What a region's fields are given (a link address, a prompt, the help text, default and list entries of a form field, the list items of a content control) is part of its text; field keywords, switches and layout settings are not.

A region's text is also what goes with it in other kinds of content: the documents and packaged files embedded in it, by the same rules (their own core properties, who made the file and when, apart), the text EMF and WMF pictures draw, and numbers and dates as charts, cells and conditional formats show them. If something a region removed cannot be read (an embedded object of another kind, a part of no known kind, a metafile with text in glyph numbers), the file is not `Verified`.

Names are not text: the name of a removed shape, drawing or bookmark, and a removed content control's alias and tag, are **not** looked for elsewhere.

After writing, the output zip is read with the container reader (limits applied) and every entry is checked: entry names; for XML, every decoded text node, attribute value (also percent-decoded), comment, element and attribute name (literals only), the text of every paragraph-like unit in every way it can be read, and the raw bytes (literals); for binary entries the literal as UTF-8/UTF-16LE/Latin-1 bytes and every printable run; zips inside zips, recursively (a zip that cannot be read is searched as bytes). Beyond the entries the verifier reads what a reader of the file would: the zip headers (names, comments, extra fields), compound-file streams as the reader sees them (a string across two sectors that are not neighbours), macro source after decompression, packages stored inside object streams, gzip and zlib data inside binary parts (a compressed text chunk of a picture, a compressed file), `_xHHHH_` escapes and base64 values, percent-encoding to any depth, and the text of included HTML, RTF and quoted-printable parts. Whatever of this it finds and the redaction could not remove is a survivor, so `Verified` is false.

The readings are checked by a second implementation, separate from the one that removes. `Verified` also becomes false, with `redaction.unchecked` naming the entry, when the file holds something the check cannot read the way its application would: an embedded object with a stream of a kind not listed below, an imported HTML or RTF chunk, an XML part that does not parse, any binary kind not listed here, a zip that cannot be opened. Kinds that do not stop verification: pictures, audio, video, fonts (their pixels, sound and glyphs are not read), printer settings and caption files (`text/vtt`; one in an unrecorded encoding stops it). An ActiveX control's binary and a `text/plain` part do stop it. A plan with regions only is judged by the final check, below. XML of a vocabulary that is not Office Open XML (SVG, ODF, Word and Excel 2003 XML, custom data) is also searched with its text joined across elements, with and without a space. An embedded zip that is not an Office package (an ODF file, for example) and list numbering with words of its own inside an embedded document make `Verified` false. A match whose text lies inside a mark that was written is not a survivor, so a pattern such as `.+` does not fail on its own marks.

**A file with a macro project is never `Verified`.** The project also holds compiled copies of its code, which are not read. Remove the macros first (`RemoveVbaProject()`, or sanitise the file), save, and redact that file.

What ordinary files hold that can be read is read, and does not by itself stop `Verified`:

- **Fields that build their result** (`IF`, `QUOTE`, `SET`, `ASK`, `FILLIN`, `SYMBOL`, `MERGEFIELD` with `\b` or `\f`, quoted text in a number or date picture, nested fields). The verifier does not update fields. For a literal, the field stops `Verified` only when a text its instruction could give can be part of the match, with the rest of the match standing before and after the field in the paragraph. A nested field whose value comes from elsewhere in the document (`DOCPROPERTY`, `REF`, ...) stops it. For a regular expression, every such field stops it.
- **Formulas** are judged by results: those calculated here, and what the file has stored. One that cannot be calculated here (an unknown or external function, `CELL`, a link to another workbook, a syntax not read) or that is circular is reported as `redaction.formula-not-calculated`, which does not stop `Verified`; the application may show something else when it calculates. One that cannot be calculated and has no stored result stops it. The target of a `HYPERLINK` formula is calculated and matched.
- **EMF and WMF pictures**: the strings of their text records are searched, one by one and run together. Text stored as glyph numbers, 8-bit text outside ASCII, the poly-text and draw-text records, and embedded documents in comments stop `Verified`.
- **Embedded objects** (compound files): stream by stream. Descriptions and property sets, a metafile preview, an Office package, and a packaged file that is a zip or a `.txt`, `.log`, `.csv` or `.tsv` text are read; any other stream (a binary Word or Excel object, an equation) stops `Verified`.

## The final check

After the verification above, a second check reads the written bytes on their own: it uses nothing the removal or the verification worked out, only the file, the matches and the text the regions took out. `Verified` needs both to find nothing.

- **Everything is read:** every zip entry, name, comment and byte outside an entry; every XML attribute value, text, comment and processing instruction; nested zips, gzip and base64 data at any depth (markup held in base64 is read as markup); the streams of embedded objects; picture metadata, and the drawing-store records some converters leave after the end of a picture; the text records of EMF and WMF pictures; SVG; caption tracks; font name tables.
- **Markup of a namespace that is not known** is data: each value is searched, and the texts under it are searched again run together in the order they are written. Where such markup stands inside a paragraph, run, cell text or equation it could change what is shown, and the file is not verified.
- **What cannot be read or worked out is not verified** (`redaction.unrecognised`, with the place): a part of an unknown kind; unknown markup inside text; a field that may write text of its own; a list that is in use whose number format writes words that could be part of a match; text set to read right to left by an override; imported HTML, RTF or mail content; a macro project; an OLE object or control that cannot be read; an XML part that declares an encoding other than UTF-8, UTF-16 or ASCII; metafile text drawn by glyph number, or a metafile holding another drawing; a thumbnail; a formula without a stored result that cannot be calculated; and a damaged or oversized file.
- **Also not verified:** a metafile record that may write text and is not read; 8-bit metafile text in a character set that is not known, when what is searched for is more than plain ASCII; a SET field built from a field without a stored result. A stored date is also searched as each bound date control of the file would write it.
- **Custom XML** is searched as data, value by value and run together, whether or not anything is bound to it.
- **Data that no application shows** is searched and does not block verification: printer settings, a sheet's custom properties, cleared trash entries, and hashes or other coded values of no known shape.
- **Literal matches** are found however the file splits them, with straight and curly quotes, ordinary and no-break spaces and hyphens treated as the same and invisible characters ignored; any stretch that some reader may not show (tracked changes, hidden text, alternate content, list labels) may be skipped. What one switch shows or hides is skipped or read as a whole: the runs of one branch of alternate content, and runs of the same formatting that only the hidden-text settings can hide. Patterns are matched exactly, on a bounded set of those readings. Where a file's formatting shows text in capitals, what that formatting can reach is also searched in capitals; a workbook's cells, pictures and objects are read as stored, and so are properties and custom data unless a field or content control brings them into the body. A held file is judged by its own formatting.
- **Layout settings are not text:** an attribute that only sets layout or appearance (an indent, a size, a colour, the identifier of an editing session) and holds nothing but a number, colour, truth value, cell address or fixed word of the format is not matched.
- **Names the format gives** to a kind of content, an element or an attribute are not text: this check lists a match spelled only by one (`redaction.format-name`) and does not count it against `Verified`; the search before it may still report it (see Known gaps). Part names that are not the usual ones, and names of a namespace that is not known, are searched as text.
- **Formulas** are judged by stored results, not by their patterns; of a formula's own text, removed region text is looked for only in the strings it quotes. A formula saved without a result, a defined name and a drop-down list are calculated in memory.
- **Regions.** A region that names nothing, holds nothing or still has content afterwards is not verified (`redaction.region-empty`, `redaction.region-text-remains`). A cell region takes in every merged range it touches. The text the region held, and whatever else disappeared with it, is looked for in the written file, in every reading a person can choose; each place it is found is listed as `redaction.region-copy` and the file is not verified.
- **Number formats.** A stored number or date (also one stored as ISO 8601 text) is searched as its format shows it. The check keeps its own list of formats whose shown text it knows: codes without a language or in English, and full month and day names in German, French, Spanish, Italian, Dutch, Portuguese, Swedish, Danish and Norwegian. Other languages' names, abbreviated names and AM/PM in other languages, `aaa`, `[DBNum]`, other calendars and the built-in East Asian and Thai format numbers are not on it. A cell, pivot value or chart number under such a format that could spell the search makes the file not verified, and the report names the place.
- **Text in a drawing is read where it is placed:** the text records of EMF and WMF pictures are searched as written and in the order of their positions, and records that share a line or column are also tried as pieces of a match in any order.
- **Where there is more to try than is tried** (list numbers above 10,000; very many chart numbers, labels and formats; more than 1,024 sheet names for a header that names its sheet; very many kinds of formatting or list numbers in one very long stretch) the file is not verified and the report names the place.
- **Accented characters.** Composed and decomposed forms are compared as the same. An application that runs with invariant globalization has no tables for that; there, a file in which the other form could stand is not verified.
- **Pictures, sound and video are not read** beyond what is listed above: words shown in their pixels or spoken are not found, and `redaction.pictures-not-read` says how many there are. The first verification searches the bytes of audio, video, icon and JPEG XR files for a literal; the final check does not search them.

## Locations covered

Each is exercised by the generated torture packages in `tests/OneDocument.Redaction.Tests` (secret planted in every row; raw search of every decompressed entry of the output, recursively, finds nothing; extracted text equals the original with only the secret replaced).

| Location | How |
|---|---|
| Body text, across runs, tables, structured-document-tag content, text boxes (`mc:Choice` and `mc:Fallback`), vector text boxes | paragraph readings |
| Tracked changes, hidden text, alternate content, ruby | paragraph readings (see Matching) |
| Comments and replies, footnotes, endnotes, headers, footers, glossary document | same, every part |
| Alt text, titles, names (`docPr`, `cNvPr`, `descr`, `title`), hyperlink screen tips, anchors | attribute pass |
| Hyperlink and link targets | external relationship pass |
| Bookmark names, defined names, sheet names, table names, structured-document-tag alias/tag | attribute pass (identifier mark) |
| Field codes and cached field results (TOC, REF, DOCPROPERTY) | code stream and result text, each with the same readings |
| Page header and footer strings of sheets and charts | as written and without formatting codes |
| Content-control values and their bound custom XML parts | paragraph join; custom XML text nodes |
| Document properties (core, extended, custom) | text and attribute pass |
| Settings document variables, styles names | attribute pass |
| Charts: `c:strCache`/`c:numCache`, titles, embedded chart workbooks | text pass; embedded packages processed recursively |
| SmartArt data models and cached drawings | text pass |
| Speaker notes, layouts and masters | text pass |
| Sheet values, inline strings, shared strings, formulas and cached values | cell rules; string table; formula text |
| Cell notes and their legacy drawing, data-validation lists, page-setup headers/footers | text and attribute pass |
| Pivot caches (definitions, shared items, records) | attribute pass; numbers become string items |
| External-link caches and paths | cell rule (`t="str"`); relationship pass |
| Embedded OLE objects, macro projects, picture metadata | raw overwrite; reported as `redaction.opaque-part` |
| Thumbnails | dropped (rasters of the content), reported as `thumbnail` |
| Zip entries that are not parts | verified; reported by the verifier if they hold a match |
| Zip comments (archive and per entry) and extra fields of the local and central headers | blanked in the written file, all but the zip64 sizes; `zip-metadata` counts those that held something other than times, owners and padding; the verifier searches every header |
| Streams of compound files (embedded objects, printer settings, macro projects) | searched and overwritten stream by stream through the sector chains, so a string split across sectors is found; the file's structure is unchanged |
| Text chunks of PNG pictures (`tEXt`, `zTXt`, `iTXt`, also when deflated) | a chunk with a match is dropped whole; the other chunks keep their checksums |
| Preview images (`docProps/thumbnail.*`) | dropped, also when no relationship points to them |
| SpreadsheetML `_xHHHH_` escapes, base64 values | decoded for matching, written back in the same form |

## Known gaps

What redaction does not cover. The report says so where it can tell.

- **Text put together by the application** is read only as described above: what a formula that cannot be calculated here would show, what a field takes from outside the file (mail-merge data, typed answers, the date) and picture bullets are not known.
- **Text that only looks joined** is not: separate cells, shapes, text boxes or paragraphs placed side by side.
- **Custom XML** and other free-form XML is matched one text node or attribute at a time; a word split across elements there is not found.
- **Imported HTML and RTF chunks and embedded objects of other kinds** are searched as raw bytes only, so text split by formatting or tracked changes inside them stays: the report has `redaction.unchecked`. Remove them with the sanitise operations.

- **Part names** (including names inside `[Content_Types].xml` and relationship targets) that contain a match are not renamed: `redaction.part-name`, and the verifier reports the survivor.
- **Element and attribute names**, **namespace URIs** and **relationship identifiers** are not rewritten (a secret used as a custom XML element name, a namespace, an `r:id`): the verifier reports a survivor.
- **XML parts in a legacy encoding** (declared `iso-8859-1` and the like; Office does not read them either) are searched as bytes only: `redaction.part-not-xml`, and the verifier reports what character references hide.
- **Compressed or encrypted binary content** is not rewritten: a macro project's compressed source, a package stored inside an object stream, a gzip file, an included RTF or mail archive. `redaction.opaque-part` lists every such part and the verifier decodes what it can (macro source, nested packages, deflated data, RTF text, quoted-printable), so a secret that is still readable there makes `Verified` false. Remove macros and objects with the matching sanitise operations instead.
- **An encrypted source** is decrypted to be read; the written file is not encrypted. Encrypt the result afterwards.
- **A secret inside a picture's pixels**, or in an image format whose metadata is compressed other than PNG text chunks, is not read.
- **Derived values**: also a table of contents, a cross-reference result or a count in `docProps/app.xml` (`Words`, `Characters`) that follows from removed text: `redaction.region-copy` names the first kind; the counts are numbers, not text.
- **Pictures** are not read for text in pixels. Redact a picture by region.
- **Derived values**: formulas elsewhere that depend on an emptied range keep their cached values (recalculate after a region); a pivot cache built from an emptied range keeps its values (`redaction.pivot-cache-source`; remove the pivot or match its text).
- **Array formulas and data tables** whose first cell is emptied while their range reaches outside the region: `redaction.shared-formula-extent`; the outside cells keep their last values. (Shared formulas are not a gap: the outside cells get their own formulas.)
- **Matches that cross paragraphs** every reader sees as separate, or sit in two different parts, are not found as one match.
- **Words of the format** (see Format values) that hold a match also stay in element and attribute names, where the search for survivors reports them: a term such as `word` or `comment` leaves the report not `Verified`.
- **Opening the output in Office**: the places above are checked against the schemas and naming rules; formulas in rules that hold an identifier mark, and slicers, have not been confirmed in Excel.
- Rendered redaction as black boxes beyond the `█` mark, and PDF redaction, are not part of this operation.
- Office confirmations (opening each output without a repair prompt) are in `testdata/redaction/ORACLE-REQUEST.md`, unanswered until the Office run.

## Report

`RedactionReport.Items` (category, part, count), `Gaps` (code, location, message), `Survivors`, `Verified`, `OutputFormat`, `Converted`, `TotalReplacements`. Categories: `body`, `comments`, `notes`, `headers-footers`, `chart`, `smartart`, `speaker-notes`, `layouts-masters`, `slide`, `shared-strings`, `sheet`, `pivot`, `external-link-cache`, `custom-xml`, `workbook`, `drawing`, `glossary`, `properties`, `other`, `hyperlink-target`, `binary-overwrite`, `thumbnail`, `zip-metadata`, `formula-replaced`, `formatted-value`, `field-unlinked`, `region`, `region-*` (`region-link` counts the links to removed slides).

Gap codes: `redaction.unchecked`, `redaction.readings-unchecked`, `redaction.mixtures-not-tried`, `redaction.region-copy`, `redaction.part-name`, `redaction.part-not-xml`, `redaction.embedded-package`, `redaction.opaque-part`, `redaction.depth`, `redaction.region-not-applicable`, `redaction.region-failed`, `redaction.shared-formula-extent`, `redaction.pivot-cache-source`, `redaction.animations-removed`, `redaction.unrecognised`, `redaction.region-empty`, `redaction.region-text-remains`, `redaction.region-short-values`, `redaction.pictures-not-read`, `redaction.not-read`, `redaction.typographic-variant`, `redaction.formula-not-calculated`. The last three and `redaction.mixtures-not-tried` are information: they do not affect `Verified`. They live in the report, not in the open-time defect list.
