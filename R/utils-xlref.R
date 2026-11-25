
# == shared helpers for Excel cell references (a1ToR1C1, r1C1ToA1) ===========

# Excel worksheet limits
.xlMaxRow <- 1048576
.xlMaxCol <- 16384


#' @noRd
# column letters -> number; callers allow at most 3 letters, so no overflow.
# chartr() instead of toupper(), which is locale-dependent (Turkish i);
# NA for a letter outside A-Z (in some locales [A-Za-z] matches more)
.xlColNum <- function(s) {
  s <- chartr("abcdefghijklmnopqrstuvwxyz", "ABCDEFGHIJKLMNOPQRSTUVWXYZ", s)
  d <- match(strsplit(s, "", fixed = TRUE)[[1L]], LETTERS)
  sum(d * 26^(rev(seq_along(d)) - 1))
}


#' @noRd
# column number -> letters (bijective base 26)
.xlColLetters <- function(n) {
  s <- ""
  while (n > 0) {
    r <- (n - 1) %% 26
    s <- paste0(LETTERS[r + 1], s)
    n <- (n - 1) %/% 26
  }
  s
}


#' @noRd
# optional sheet prefix at the start: quoted ('' escapes a quote, may
# contain "!") or unquoted (also 3-D "Sheet1:Sheet3!" and "[Book]Sheet!").
# A further "!" in the remainder (a qualifier on the second end of a range,
# "Sheet1!A1:Sheet1!B2") is an error.
.xlSplitSheet <- function(s) {
  sheet <- regmatches(s, regexpr("^('([^']|'')*'|[^'!]+)!", s))
  if (!length(sheet)) sheet <- ""
  ref <- substring(s, nchar(sheet) + 1L)
  if (grepl("!", ref, fixed = TRUE))
    stop("Only one sheet prefix at the start is supported: ", s,
         call. = FALSE)
  list(sheet = sheet, ref = ref)
}


#' @noRd
# split a reference into its one or two range ends
.xlSplitRange <- function(ref, full) {
  parts  <- strsplit(ref, ":", fixed = TRUE)[[1L]]
  nColon <- nchar(ref) - nchar(gsub(":", "", ref, fixed = TRUE))
  if (nColon > 1L || length(parts) != nColon + 1L || !all(nzchar(parts)))
    stop("Invalid Excel range: ", full, call. = FALSE)
  parts
}


#' @noRd
# both ends of a range of the same kind; whole rows and columns as a range
.xlCheckKinds <- function(types, full) {
  if (length(types) == 1L && types != "cell")
    stop("Entire rows or columns must be given as a range: ", full,
         call. = FALSE)
  if (length(types) == 2L && types[1L] != types[2L])
    stop("Both ends of a range must be of the same kind: ", full,
         call. = FALSE)
  invisible(TRUE)
}


#' @noRd
.xlCheckLimits <- function(p, full) {
  if (!is.null(p$col) && (is.na(p$col) || p$col < 1 || p$col > .xlMaxCol))
    stop("Column outside Excel worksheet limits: ", full, call. = FALSE)
  if (!is.null(p$row) && (is.na(p$row) || p$row < 1 || p$row > .xlMaxRow))
    stop("Row outside Excel worksheet limits: ", full, call. = FALSE)
  invisible(p)
}


#' @noRd
.xlCheckRC <- function(rc) {
  if (!is.character(rc) || length(rc) != 1L || is.na(rc) ||
      !grepl("^[A-Za-z]{2}$", rc) ||
      toupper(substr(rc, 1L, 1L)) == toupper(substr(rc, 2L, 2L)))
    stop("'rc' must be a string of two different letters", call. = FALSE)
  invisible(rc)
}
