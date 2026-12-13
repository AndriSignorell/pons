
# == Word documents: open, save, headings, breaks =============================


#' Open, Save and Save a Word Document Under a New Name
#'
#' `wrdOpen()` opens a document in Word, `wrdSave()` saves the active
#' document and `wrdSaveAs()` saves it under a new name or in another
#' format, e.g. as PDF. Together with bookmarks ([toWrd()] with
#' `bookmark = `) they allow a report to be updated by a script: open it,
#' refill the bookmarks, save it.
#'
#' @param file path of the document.
#' @param visible logical, whether a Word instance started by `wrdOpen()`
#'   is visible. Has no effect if Word is already running.
#' @param format the file format, one of `"docx"`, `"docm"`, `"doc"`,
#'   `"pdf"`, `"rtf"`, `"txt"` or `"odt"`. By default taken from the file
#'   extension.
#' @param overwrite logical, whether an existing file may be replaced.
#'   Defaults to `FALSE`. The existing file is kept until the new one has
#'   been written, and restored if saving fails.
#' @param wrd a Word COM object, by default the current session, see
#'   [getWrd()].
#'
#' @return
#' `wrdOpen()` returns the opened document (a COM object) invisibly,
#' `wrdSave()` and `wrdSaveAs()` the path of the saved file.
#'
#' @details
#' `wrdOpen()` uses a running Word instance or starts one and makes it the
#' current session. `wrdSave()` needs a document that has been saved
#' before; a new document is saved with `wrdSaveAs()`. With
#' `format = "pdf"` the document is exported, it stays open in Word under
#' its former name.
#'
#' @seealso [newWrd()], [closeWrd()], [toWrd()], [wrdBookmark()]
#'
#' @examples
#' \dontrun{
#' wrdOpen("report.docx")
#' toWrd(summary(lm(Fertility ~ ., swiss)), bookmark = "bmtModel")
#' wrdSave()
#' wrdSaveAs("report.pdf")
#' }
#'
#' @name wrdOpen
NULL


#' @rdname wrdOpen
#' @export
wrdOpen <- function(file, visible = TRUE) {

  if (!is.character(file) || length(file) != 1L || is.na(file))
    stop("'file' must be a single file name", call. = FALSE)
  if (!file.exists(file))
    stop("file not found: ", file, call. = FALSE)

  # the instance only: getWrd() would first add an empty document
  wrd <- .findWrd()
  if (is.null(wrd)) {
    wrd <- .createCOMApp("Word.Application", visible = visible)
    setWrd(wrd)
  }

  doc <- wrd[["Documents"]]$Open(
    FileName = normalizePath(file, winslash = "\\"))
  invisible(doc)
}


#' @rdname wrdOpen
#' @export
wrdSave <- function(wrd = NULL) {

  doc <- .resolveWrd(wrd)[["ActiveDocument"]]
  if (!nzchar(doc[["Path"]]))
    stop("the document has not been saved yet, use wrdSaveAs()",
         call. = FALSE)

  doc$Save()
  invisible(doc[["FullName"]])
}


#' @rdname wrdOpen
#' @export
wrdSaveAs <- function(file, format = NULL, overwrite = FALSE, wrd = NULL) {

  # WdSaveFormat codes (not all are in wdConst, which predates Word 2007)
  code <- .fileFormatCode(file, format, c(
    docx = 16, docm = 13, doc = 0, pdf = 17, rtf = 6, txt = 2, odt = 23))
  doc  <- .resolveWrd(wrd)[["ActiveDocument"]]

  .saveFile(file, overwrite, function(path) {
    if (code == 17)  # pdf: export, the document stays as it is
      doc$ExportAsFixedFormat(OutputFileName = path, ExportFormat = 17)
    else
      doc$SaveAs2(FileName = path, FileFormat = code)
  })
}



#' Insert a Heading or a Page Break into Word
#'
#' `wrdHeading()` writes text as a heading of the given level, using
#' Word's built-in heading styles. `wrdPageBreak()` inserts a page break or
#' a section break.
#'
#' @param x a character vector; each element becomes a heading.
#' @param level the heading level, an integer from 1 to 9.
#' @param type `"page"` for a page break (default) or `"section"` for a
#'   section break starting on the next page.
#' @param wrd a Word COM object, by default the current session, see
#'   [getWrd()].
#'
#' @return `NULL`, invisibly.
#'
#' @details
#' The built-in heading styles are addressed by their numeric constants,
#' so they are found whatever the language of the Word installation
#' ("Heading 1", "Überschrift 1", "Titre 1", ...). Their appearance is
#' defined in the document or its template. The paragraph after the
#' heading gets the style Word defines as following the heading, usually
#' "Normal".
#'
#' @seealso [toWrd()]
#'
#' @examples
#' \dontrun{
#' wrdHeading("Results")
#' toWrd("Some text.")
#' wrdHeading("Details", level = 2)
#' wrdPageBreak()
#' }
#'
#' @export
wrdHeading <- function(x, level = 1L, wrd = NULL) {

  if (!is.character(x) || !length(x) || anyNA(x))
    stop("'x' must be a character vector without NA", call. = FALSE)
  if (!is.numeric(level) || length(level) != 1L || is.na(level) ||
      level != round(level) || level < 1 || level > 9)
    stop("'level' must be an integer from 1 to 9", call. = FALSE)

  toWrd(x, style = pons::wdConst[[paste0("wdStyleHeading", level)]],
        newpara = TRUE, wrd = wrd)
}


#' @rdname wrdHeading
#' @export
wrdPageBreak <- function(type = c("page", "section"), wrd = NULL) {

  type <- match.arg(type)
  code <- switch(type,
                 page    = pons::wdConst$wdPageBreak,
                 section = pons::wdConst$wdSectionBreakNextPage)

  sel <- .resolveWrd(wrd)[["Selection"]]
  sel$Collapse(Direction = pons::wdConst$wdCollapseEnd)
  sel$InsertBreak(Type = code)

  invisible()
}



# == shared helpers for saving (Word and Excel) ================================

#' @noRd
# format code from 'format' or the file extension
.fileFormatCode <- function(file, format, codes) {

  if (!is.character(file) || length(file) != 1L || is.na(file) ||
      !nzchar(file))
    stop("'file' must be a single file name", call. = FALSE)

  if (is.null(format)) {
    format <- if (grepl(".", basename(file), fixed = TRUE))
      tolower(sub(".*\\.", "", basename(file))) else ""
    if (!format %in% names(codes))
      stop("cannot derive the format from the file extension of '", file,
           "', use 'format' (one of ",
           paste(dQuote(names(codes), FALSE), collapse = ", "), ")",
           call. = FALSE)
  }

  if (!is.character(format) || length(format) != 1L ||
      !format %in% names(codes))
    stop("'format' must be one of ",
         paste(dQuote(names(codes), FALSE), collapse = ", "), call. = FALSE)

  codes[[format]]
}


#' @noRd
# Saves with save(path), path being the absolute path of 'file'. An existing
# file is an error unless overwrite = TRUE. Office would stop with a
# confirmation dialog, so the file is moved aside first (same directory,
# hence a plain rename) and only removed once save() has succeeded. If
# save() fails, a partly written file is removed and the old one restored.
.saveFile <- function(file, overwrite, save) {

  if (!is.logical(overwrite) || length(overwrite) != 1L || is.na(overwrite))
    stop("'overwrite' must be TRUE or FALSE", call. = FALSE)

  path <- normalizePath(file, winslash = "\\", mustWork = FALSE)
  if (!dir.exists(dirname(path)))
    stop("directory not found: ", dirname(path), call. = FALSE)

  if (dir.exists(path))
    stop("a directory of this name exists: ", path, call. = FALSE)

  backup <- NULL
  if (file.exists(path)) {
    if (!overwrite)
      stop("file exists: ", path, ", use overwrite = TRUE", call. = FALSE)
    backup <- tempfile(".pons-backup-", tmpdir = dirname(path))
    if (!file.rename(path, backup))
      stop("cannot replace ", path, ", is it open?", call. = FALSE)
  }

  done <- FALSE
  on.exit({
    if (done) {
      if (!is.null(backup)) unlink(backup)
    } else {
      # a failed save: remove what it may have left, restore the old file
      if (file.exists(path)) unlink(path)
      if (!is.null(backup) && !file.rename(backup, path))
        warning("could not restore ", path, ", the former file is ",
                backup, call. = FALSE)
    }
  }, add = TRUE)

  save(path)
  # a normal return is not enough: Office must have written the file
  if (!file.exists(path) || dir.exists(path))
    stop("no file was written: ", path, call. = FALSE)
  done <- TRUE

  invisible(path)
}
