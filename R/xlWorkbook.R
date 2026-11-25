
# == Excel workbooks: open, save, named ranges ================================


#' Open, Save and Save an Excel Workbook Under a New Name
#'
#' `xlOpen()` opens a workbook in Excel, `xlSave()` saves the active
#' workbook and `xlSaveAs()` saves it under a new name or in another
#' format, e.g. as PDF.
#'
#' @param file path of the workbook.
#' @param visible logical, whether an Excel instance started by `xlOpen()`
#'   is visible. Has no effect if Excel is already running.
#' @param format the file format, one of `"xlsx"`, `"xlsm"`, `"xlsb"`,
#'   `"xls"`, `"csv"` or `"pdf"`. By default taken from the file extension.
#' @param overwrite logical, whether an existing file may be replaced.
#'   Defaults to `FALSE`. The existing file is kept until the new one has
#'   been written, and restored if saving fails.
#' @param xl an Excel COM object, by default the current session, see
#'   [getXl()].
#'
#' @return
#' `xlOpen()` returns the opened workbook (a COM object) invisibly,
#' `xlSave()` and `xlSaveAs()` the path of the saved file.
#'
#' @details
#' `xlOpen()` uses a running Excel instance or starts one and makes it the
#' current session. `xlSave()` needs a workbook that has been saved before;
#' a new workbook is saved with `xlSaveAs()`. With `format = "csv"` only
#' the active worksheet is saved. With `format = "pdf"` the workbook is
#' exported, it stays open in Excel under its former name.
#'
#' @seealso [newXl()], [closeXl()], [xlGetRange()], [xlNamedRanges()]
#'
#' @examples
#' \dontrun{
#' xlOpen("data.xlsx")
#' d <- xlGetRange(range = "A1:D20")
#' xlSaveAs("data.pdf")
#' }
#'
#' @name xlOpen
NULL


#' @rdname xlOpen
#' @export
xlOpen <- function(file, visible = TRUE) {

  if (!is.character(file) || length(file) != 1L || is.na(file))
    stop("'file' must be a single file name", call. = FALSE)
  if (!file.exists(file))
    stop("file not found: ", file, call. = FALSE)

  xl <- getXl(create = FALSE)
  if (is.null(xl))
    xl <- newXl(visible = visible)

  wb <- xl[["Workbooks"]]$Open(
    Filename = normalizePath(file, winslash = "\\"))
  invisible(wb)
}


#' @rdname xlOpen
#' @export
xlSave <- function(xl = NULL) {

  wb <- .activeWorkbook(xl)
  if (!nzchar(wb[["Path"]]))
    stop("the workbook has not been saved yet, use xlSaveAs()",
         call. = FALSE)

  wb$Save()
  invisible(wb[["FullName"]])
}


#' @rdname xlOpen
#' @export
xlSaveAs <- function(file, format = NULL, overwrite = FALSE, xl = NULL) {

  # XlFileFormat codes; pdf (-1 here) is exported, not saved
  code <- .fileFormatCode(file, format, c(
    xlsx = 51, xlsm = 52, xlsb = 50, xls = 56, csv = 6, pdf = -1))
  wb   <- .activeWorkbook(xl)

  .saveFile(file, overwrite, function(path) {
    if (code == -1)  # xlTypePDF = 0
      wb$ExportAsFixedFormat(Type = 0, Filename = path)
    else
      wb$SaveAs(Filename = path, FileFormat = code)
  })
}



#' List the Named Ranges of an Excel Workbook
#'
#' Lists the names defined in the active workbook, with the range or
#' formula they refer to. The content of a named range is read with
#' [xlGetRange()], which accepts a name as `range`.
#'
#' @param hidden logical, whether hidden names (e.g. those Excel uses for
#'   filters and print areas) are included. Defaults to `FALSE`.
#' @param xl an Excel COM object, by default the current session, see
#'   [getXl()].
#'
#' @return A data frame with the columns `name`, `refersTo` (the reference
#'   or formula in A1 notation, starting with `=`) and `visible`, one row
#'   per name. Names with worksheet scope are prefixed with the worksheet,
#'   as in Excel (`Sheet1!rate`).
#'
#' @seealso [xlGetRange()], [r1C1ToA1()]
#'
#' @examples
#' \dontrun{
#' xlNamedRanges()
#' xlGetRange(range = "SalesData")
#' }
#'
#' @export
xlNamedRanges <- function(hidden = FALSE, xl = NULL) {

  if (!is.logical(hidden) || length(hidden) != 1L || is.na(hidden))
    stop("'hidden' must be TRUE or FALSE", call. = FALSE)

  nms <- .activeWorkbook(xl)[["Names"]]
  n   <- nms[["Count"]]

  items <- lapply(seq_len(n), function(i) nms$Item(i))
  res <- data.frame(
    name     = vapply(items, function(z) as.character(z[["Name"]]), ""),
    refersTo = vapply(items, function(z) as.character(z[["RefersTo"]]), ""),
    visible  = vapply(items, function(z) isTRUE(as.logical(z[["Visible"]])),
                      NA),
    stringsAsFactors = FALSE
  )

  if (!hidden)
    res <- res[res$visible, , drop = FALSE]
  rownames(res) <- NULL
  res
}



# == internal helpers ==========================================================

#' @noRd
.resolveXl <- function(xl) {
  if (is.null(xl)) getXl() else xl
}


#' @noRd
.activeWorkbook <- function(xl) {
  wb <- .resolveXl(xl)[["ActiveWorkbook"]]
  if (is.null(wb))
    stop("no workbook open in Excel", call. = FALSE)
  wb
}
