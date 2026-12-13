# pons (development version)

## Bug fixes

- Word functions failed with "object 'wdConst' not found" when pons was
  not attached (e.g. `pons::wrdPageBreak()` or calls from other
  packages); the constants are now always taken from the namespace.
- `wrdDeleteBookmark(wrd = )` could delete a bookmark of the same name in
  another Word instance.
- `toWrd(bookmark = )` cleared an existing bookmark before its arguments
  were checked and its plot rendered, so that an invalid argument (`font`,
  `align`, ...) or a failing plot lost the old content. Plots are now
  rendered first, all other output runs through the method up to its first
  Word access before the bookmark is touched. Clearing and writing form
  one undo step in Word 2010 and later, which is undone if writing fails -
  only once the document has demonstrably been changed (a deletion that
  succeeded, or a changed document length); in doubt there is no undo, so
  that the user's last action is never taken back. A generated name (`bookmark = TRUE`) that is already in
  the document is drawn anew instead of replacing that bookmark.
- `wrdRenameBookmark()` deleted the old bookmark before adding the new
  one and lost it if that failed; the new name is checked first.
- Symbol substitution in Word tables turned `10^20` into `10²0`.
- `xlView()` of a `glm` computed the pseudo R² against a null model on
  different observations when the model was fitted with `subset`; the null
  model is now fitted to the model's own response, weights and offset.
  Without a likelihood (quasi families) they are `NA`; models fitted with
  `y = FALSE` are supported.
- `xlView()` of `lm` and `glm` models with `na.exclude` reported n
  including the missing rows, and `fitted = TRUE` failed. The F test of
  `lm` was labelled `"p value.value"`.
- `xlView()`: forbidden characters (`:`, `[`, ...) were left in sheet
  names; `summary()` of a vector failed; a one-way table got three columns;
  matrix columns of a model frame (`poly()`) were written into one column.
- `xlParseRange()` / `xlImport()`: logical values and full numeric precision
  were lost under a text header; text starting with a date
  (`"2024-01-01 12:30"`) was cut to the date; headers of several areas were
  made syntactic (`Patient.ID`); generated code rounded doubles to 15
  digits, dropped the area addresses and wrote non-syntactic variable names
  without backticks.
- `dlgBookmark()` could show a deleted bookmark again after a second
  deletion.
- `wrdOpen()` added an empty document to a running Word before opening the
  file.

## Other changes

- `closeWrd()` and `closeXl()` document that they quit the whole application,
  also an instance started by the user; `closeWrd()` checks `save`.
- The RStudio add-ins for bookmarks build their calls from parsed language
  objects instead of `eval(parse())` of generated source.
- Unused imports (readxl, writexl, `pharos::strLeft()`) removed.

# pons 0.1.1

First release on CRAN.

pons connects R to Microsoft Word and Excel through the Component Object
Model and supplies the Office layer of the DescToolsX package suite. It
runs on Windows only and requires a local Office installation and the
package RDCOMClient (from the Omegahat repository, see DESCRIPTION).

## Word

- `toWrd()` writes the common R classes into a running Word document:
  text and printed output, data frames, matrices and tables as formatted
  Word tables (header rules, decimal alignment, `pharos::fm()` number
  formatting, relabelling via `labels`), and the `TOne` and `TMod` tables
  of the suite.
- Plots: captured plotting code (`wrdPlot()`), recorded base graphics,
  `ggplot` and `trellis` objects are inserted as pictures of a given size
  in cm (png, emf or svg).
- `font = "fix"` writes in the paragraph style "R Output", which can be
  designed in Word or a template (`options(pons.fixstyle = )`).
- Updatable reports: `toWrd(..., bookmark = )` encloses any output in a
  Word bookmark and replaces it in place when the script is run again.
  Bookmarks can be managed with `wrdAddBookmark()`, `wrdBookmark()`,
  `wrdBookmarks()`, `wrdRenameBookmark()`, `wrdReplaceBookmarkText()`,
  `wrdDeleteBookmark()` and `wrdGoto()`.
- `wrdHeading()` writes headings in Word's built-in heading styles,
  whatever the language of Word; `wrdPageBreak()` inserts page and section
  breaks.
- `wrdFont()`, `wrdPara()` and `wrdStyle()` get or set font, paragraph
  format and style of the selection.
- `wrdSymbolMap()` replaces `-`, `=>`, `<=` etc. by their typographic
  characters.
- Documents: `wrdOpen()`, `wrdSave()` and `wrdSaveAs()` (also to PDF), so
  a report can be opened, refilled and saved by a script.
- Session handling with `newWrd()`, `getWrd()`, `setWrd()`, `withWrd()`,
  `closeWrd()` and `wrdKill()`.

## Excel

- `xlGetRange()` and `xlParseRange()` read an Excel selection, including
  disjoint multi-area selections, into a data frame, matrix, list or
  table, with header handling and per-column type detection.
- `xlImport()` wraps this in a Tcl/Tk dialog and either assigns the result
  or inserts constructive R code at the editor cursor.
- `xlView()` opens data frames, matrices, tables, vectors and nested lists
  in Excel; the methods for `lm` and `glm` write the coefficient table with
  optional confidence intervals, ANOVA and fitted values.
- `xlNamedRanges()` lists the named ranges of the workbook; their content
  is read with `xlGetRange()`.
- `xlDateToDate()` and `xlDateToPOSIXct()` convert Excel serial dates,
  correcting the 1900 leap year bug and supporting the 1904 date system.
- `a1ToR1C1()` and `r1C1ToA1()` convert cell references between A1 and
  R1C1 notation, including the German Z1S1 and French L1C1 variants.
- Workbooks: `xlOpen()`, `xlSave()` and `xlSaveAs()` (also to PDF).
- Session handling with `newXl()`, `getXl()`, `setXl()`, `withXl()`,
  `closeXl()` and `xlKill()`.

## Utilities

- `cmToPts()` and `ptsToCm()` convert between centimetres and points.
- RStudio addins for sending objects to Word and Excel and for text and
  plot bookmarks.
- Vignette "Reporting to Word with pons": a short analysis of the `infert`
  data reported to Word, with plots and updatable bookmarks.

## Acknowledgements

Parts of the code and documentation were reviewed with the help of large
language models (OpenAI Codex, Anthropic Claude). Every suggestion was
assessed, edited and verified by the maintainer, who remains solely
responsible for the content of this package.
