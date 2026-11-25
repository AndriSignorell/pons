# pons 0.1.0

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
