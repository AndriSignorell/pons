
#' Convert Excel R1C1 References to A1 Notation
#'
#' Converts Excel cell and range references from R1C1-style notation to A1
#' notation, the reverse of [a1ToR1C1()].
#'
#' @param x a character vector containing Excel references in R1C1 notation.
#' @param origin a single cell reference in A1 notation, the cell the
#'   relative references are taken from (in Excel: the cell holding the
#'   formula). Dollar signs are allowed and have no effect. Defaults to
#'   `"A1"`.
#' @param rc a string of two different letters giving the row and column
#'   identifiers used in `x`. The default `"RC"` reads standard R1C1
#'   notation; use `"ZS"` for German Z1S1 or `"LC"` for French L1C1
#'   notation. Upper and lower case are accepted.
#'
#' @return
#' A character vector of the same length as `x` containing the converted
#' references. `NA` stays `NA`, an empty string stays empty.
#'
#' @details
#' A number after the row or column identifier is absolute and becomes a
#' `$` reference, e.g. `R5C2` becomes `$B$5`. An offset in square brackets,
#' or no number at all, is relative to `origin`: with `origin = "A1"`,
#' `R[4]C[1]` becomes `B5` and `RC` becomes `A1`.
#'
#' The same types of references as in [a1ToR1C1()] are supported: cells,
#' cell ranges, entire rows (`R1:R10`) and columns (`C1:C3`), mixed
#' references and worksheet-qualified references. Entire rows and columns
#' must be given as a range, and both ends of a range must be of the same
#' kind. A relative reference that points outside the worksheet, like
#' `R[-1]C` from `A1`, is an error, as are other invalid references and
#' malformed ranges. Worksheet prefixes are preserved without validating
#' the worksheet name.
#'
#' @seealso [a1ToR1C1()] for the conversion in the other direction.
#'
#' @examples
#' # absolute and relative references, taken from A1
#' r1C1ToA1("R5C2")
#' r1C1ToA1("R[4]C[1]")
#' r1C1ToA1("RC")
#' r1C1ToA1("R1C[2]")
#'
#' # relative to another cell
#' r1C1ToA1("R[-2]C[-2]", origin = "C3")
#'
#' # ranges, entire rows and columns
#' r1C1ToA1("R5C3:R20C28")
#' r1C1ToA1("C1:C3")
#' r1C1ToA1("R1:R10")
#'
#' # worksheet-qualified references
#' r1C1ToA1("'Data 2025'!R1C1:R500C24")
#'
#' # German Z1S1 notation
#' r1C1ToA1("Z5S2", rc = "ZS")
#'
#' # round trip
#' x <- c("A1", "$B$5", "C3:F20", "$A:$C", "Sheet1!$1:$10")
#' identical(r1C1ToA1(a1ToR1C1(x, origin = "D4"), origin = "D4"), x)
#'
#' @export
r1C1ToA1 <- function(x, origin = "A1", rc = "RC") {

  if (!is.character(x))
    stop("'x' must be a character vector")
  .xlCheckRC(rc)
  if (!is.character(origin) || length(origin) != 1L || is.na(origin))
    stop("'origin' must be a single cell reference")

  up <- function(s)
    chartr("abcdefghijklmnopqrstuvwxyz", "ABCDEFGHIJKLMNOPQRSTUVWXYZ", s)

  rowId <- up(substr(rc, 1L, 1L))
  colId <- up(substr(rc, 2L, 2L))

  # origin in A1 notation
  o0 <- trimws(origin)
  z  <- regmatches(o0, regexec(
    "^\\$?([A-Za-z]{1,3})\\$?([0-9]{1,7})$", o0))[[1L]]
  if (!length(z) || is.na(.xlColNum(z[2L]))) {
    if (grepl("^\\$?([A-Za-z]{1,3}|[0-9]{1,7})$", o0))
      stop("'origin' must be a single cell reference")
    stop("Invalid Excel reference: ", origin, call. = FALSE)
  }
  o <- .xlCheckLimits(list(col = .xlColNum(z[2L]), row = as.numeric(z[3L])),
                      origin)

  # a row or column component: "" or "[k]" relative, "n" absolute
  num <- "(\\[-?[0-9]{1,7}\\]|[0-9]{1,7})?"
  component <- function(s, off) {
    if (!nzchar(s))
      return(list(abs = FALSE, value = off))
    if (startsWith(s, "["))
      return(list(abs = FALSE,
                  value = off + as.numeric(substr(s, 2L, nchar(s) - 1L))))
    list(abs = TRUE, value = as.numeric(s))
  }

  # one end of a reference -> list(type, absRow, row, absCol, col)
  parsePart <- function(ref, full) {

    ref <- up(ref)

    if (length(z <- regmatches(ref, regexec(
      paste0("^", rowId, num, colId, num, "$"), ref))[[1L]])) {
      r <- component(z[2L], o$row)
      k <- component(z[3L], o$col)
      p <- list(type = "cell", absRow = r$abs, row = r$value,
                absCol = k$abs, col = k$value)

    } else if (length(z <- regmatches(ref, regexec(
      paste0("^", rowId, num, "$"), ref))[[1L]])) {
      r <- component(z[2L], o$row)
      p <- list(type = "row", absRow = r$abs, row = r$value)

    } else if (length(z <- regmatches(ref, regexec(
      paste0("^", colId, num, "$"), ref))[[1L]])) {
      k <- component(z[2L], o$col)
      p <- list(type = "col", absCol = k$abs, col = k$value)

    } else {
      stop("Invalid Excel reference: ", full, call. = FALSE)
    }

    .xlCheckLimits(p, full)
  }

  toA1 <- function(p) {
    paste0(
      if (p$type != "row")
        paste0(if (p$absCol) "$" else "", .xlColLetters(p$col)) else "",
      if (p$type != "col")
        paste0(if (p$absRow) "$" else "", as.integer(p$row)) else "")
  }

  convertOne <- function(s) {

    if (is.na(s)) return(NA_character_)
    s <- trimws(s)
    if (!nzchar(s)) return("")

    sr <- .xlSplitSheet(s)
    p  <- lapply(.xlSplitRange(sr$ref, s), parsePart, full = s)
    .xlCheckKinds(vapply(p, `[[`, "", "type"), s)

    paste0(sr$sheet, paste(vapply(p, toA1, ""), collapse = ":"))
  }

  vapply(x, convertOne, "", USE.NAMES = FALSE)
}
