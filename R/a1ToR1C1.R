
#' Convert Excel A1 References to R1C1 Notation
#'
#' Converts Excel cell and range references from A1 notation to R1C1-style
#' notation, preserving absolute and relative references.
#'
#' The row and column identifiers used in the output can be specified with
#' `rc`, allowing language-specific variants such as German Z1S1 or French
#' L1C1 notation.
#'
#' @param x a character vector containing Excel references in A1 notation.
#' @param origin a single cell reference in A1 notation, the cell the
#'   relative references are taken from (in Excel: the cell holding the
#'   formula). Dollar signs are allowed and have no effect. Defaults to
#'   `"A1"`.
#' @param rc a string of two different letters specifying the row and
#'   column identifiers used in the output, respectively. The default `"RC"`
#'   produces standard R1C1 notation. For example, use `"ZS"` for German
#'   Z1S1 notation or `"LC"` for French L1C1 notation.
#'
#' @return
#' A character vector of the same length as `x` containing the converted
#' references. `NA` stays `NA`, an empty string stays empty.
#'
#' @details
#' Absolute rows and columns are written as their number, e.g. `$B$5`
#' becomes `R5C2`. Relative rows and columns are written as the offset from
#' `origin` in square brackets; a zero offset is written without brackets,
#' as Excel does. With `origin = "A1"`, `B5` becomes `R[4]C[1]` and `A1`
#' becomes `RC`; with `origin = "C3"`, `A1` becomes `R[-2]C[-2]`.
#'
#' The following types of references are supported:
#'
#' * Cells, e.g. `A1` or `$B$5`
#' * Cell ranges, e.g. `A1:C20`
#' * Entire columns, e.g. `A:C` or `$A:$C`
#' * Entire rows, e.g. `1:10` or `$1:$10`
#' * Mixed references, e.g. `$A1` or `A$1`
#' * Worksheet-qualified references, e.g. `Sheet1!$A$1:$C$20` or
#'   `'Data 2025'!A1`; the prefix is kept as it is. Only one prefix at the
#'   start is supported, not one per end of a range.
#'
#' Entire rows and columns must be given as a range, as in Excel (`A:A`,
#' not `A`), and both ends of a range must be of the same kind. Excel
#' worksheet limits are checked: rows from 1 to 1,048,576 and columns from
#' A to XFD. Invalid cell addresses and malformed ranges raise an error.
#' Worksheet prefixes are preserved without validating the worksheet name.
#'
#' @seealso [r1C1ToA1()] for the reverse conversion.
#'
#' @examples
#' # absolute and relative references, taken from A1
#' a1ToR1C1("$A$1")
#' a1ToR1C1("A1")
#' a1ToR1C1("B5")
#' a1ToR1C1("A$1")
#' a1ToR1C1("$A1")
#'
#' # relative to another cell
#' a1ToR1C1("A1", origin = "C3")
#'
#' # ranges
#' a1ToR1C1("C5:AB20")
#' a1ToR1C1("$C$5:$AB$20")
#'
#' # entire columns and rows
#' a1ToR1C1("$A:$A")
#' a1ToR1C1("$1:$10")
#'
#' # worksheet-qualified references
#' a1ToR1C1("'Data 2025'!$A$1:$X$500")
#'
#' # vectorised input
#' a1ToR1C1(c("A1", "$B$5", "C3:F20", NA))
#'
#' # German Z1S1 and French L1C1 notation
#' a1ToR1C1("$B$5", rc = "ZS")
#' a1ToR1C1("$B$5", rc = "LC")
#'
#' @export
a1ToR1C1 <- function(x, origin = "A1", rc = "RC") {

  if (!is.character(x))
    stop("'x' must be a character vector")
  .xlCheckRC(rc)
  if (!is.character(origin) || length(origin) != 1L || is.na(origin))
    stop("'origin' must be a single cell reference")

  rowId <- substr(rc, 1L, 1L)
  colId <- substr(rc, 2L, 2L)

  # one end of a reference -> list(type, absRow, row, absCol, col)
  parsePart <- function(ref, full) {

    if (length(z <- regmatches(ref, regexec(
      "^(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,7})$", ref))[[1L]])) {
      p <- list(type = "cell", absCol = z[2L] == "$", col = .xlColNum(z[3L]),
                absRow = z[4L] == "$", row = as.numeric(z[5L]))

    } else if (length(z <- regmatches(ref, regexec(
      "^(\\$?)([A-Za-z]{1,3})$", ref))[[1L]])) {
      p <- list(type = "col", absCol = z[2L] == "$", col = .xlColNum(z[3L]))

    } else if (length(z <- regmatches(ref, regexec(
      "^(\\$?)([0-9]{1,7})$", ref))[[1L]])) {
      p <- list(type = "row", absRow = z[2L] == "$", row = as.numeric(z[3L]))

    } else {
      p <- NULL
    }

    # NA col: a letter outside A-Z matched [A-Za-z] in some locales
    if (is.null(p) || (!is.null(p$col) && is.na(p$col)))
      stop("Invalid Excel reference: ", full, call. = FALSE)

    .xlCheckLimits(p, full)
  }

  o <- parsePart(trimws(origin), origin)
  if (o$type != "cell")
    stop("'origin' must be a single cell reference")

  # absolute: number; relative: offset to origin, zero offset bare.
  # as.integer(): paste0() would write doubles such as 1e+05
  fmt <- function(id, value, abs, off) {
    if (abs) return(paste0(id, as.integer(value)))
    d <- as.integer(value - off)
    if (d == 0L) id else paste0(id, "[", d, "]")
  }

  toR1C1 <- function(p) {
    paste0(
      if (p$type != "col") fmt(rowId, p$row, p$absRow, o$row) else "",
      if (p$type != "row") fmt(colId, p$col, p$absCol, o$col) else "")
  }

  convertOne <- function(s) {

    if (is.na(s)) return(NA_character_)
    s <- trimws(s)
    if (!nzchar(s)) return("")

    sr    <- .xlSplitSheet(s)
    p     <- lapply(.xlSplitRange(sr$ref, s), parsePart, full = s)
    .xlCheckKinds(vapply(p, `[[`, "", "type"), s)

    paste0(sr$sheet, paste(vapply(p, toR1C1, ""), collapse = ":"))
  }

  vapply(x, convertOne, "", USE.NAMES = FALSE)
}
