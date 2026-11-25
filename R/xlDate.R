
#' Convert Excel Serial Dates
#'
#' Converts Excel serial date numbers, as returned for date cells read
#' through COM or from files without date formatting, to [Date] or
#' [POSIXct][DateTimeClasses] values.
#'
#' @param x a numeric vector of Excel serial dates. The integer part counts
#'   days, the fractional part is the time of day.
#' @param xl1904 logical, `TRUE` for workbooks using the 1904 date system
#'   (an option in Excel, formerly the default on the Mac). Defaults to
#'   `FALSE`, the 1900 date system.
#' @param tz a time zone specification, see [as.POSIXct()]. Excel stores no
#'   time zone; the clock time of `x` is taken as clock time in `tz`.
#'   Defaults to `"UTC"`.
#'
#' @return
#' `xlDateToDate()` returns a [Date] vector, the time of day is dropped.
#' `xlDateToPOSIXct()` returns a [POSIXct][DateTimeClasses] vector, rounded
#' to milliseconds. Both have the length of `x`; `NA` stays `NA`.
#'
#' @details
#' In the 1900 date system, serial 1 is 1 January 1900. Excel, for
#' compatibility with Lotus 1-2-3, treats 1900 as a leap year: serial 60 is
#' the non-existent 29 February 1900, and every serial from 61 on is one
#' day ahead of a plain count from 31 December 1899. The functions
#' correct this, so serials before and after 60 are both converted to the
#' correct date. Serial 60 itself (any time on that day) has no valid date
#' and gives `NA` with a warning. Serials from 0 to below 1, which hold a
#' time only, are dated 31 December 1899, as Excel shows them
#' ("1900-01-00").
#'
#' In the 1904 date system, serial 0 is 1 January 1904 and there is no such
#' irregularity.
#'
#' Negative serials are no valid Excel dates and give `NA` with a warning.
#'
#' @examples
#' xlDateToDate(c(1, 59, 61, 45658))
#' xlDateToPOSIXct(45658.75)
#'
#' # the same day in the 1904 date system
#' xlDateToDate(45658 - 1462, xl1904 = TRUE)
#'
#' # serial 60 is the non-existent 1900-02-29
#' xlDateToDate(60)
#'
#' @name xlDate
NULL


#' @rdname xlDate
#' @export
xlDateToDate <- function(x, xl1904 = FALSE) {
  as.Date(floor(.xlSerialDays(x, xl1904)), origin = "1970-01-01")
}


#' @rdname xlDate
#' @export
xlDateToPOSIXct <- function(x, xl1904 = FALSE, tz = "UTC") {

  secs <- round(.xlSerialDays(x, xl1904) * 86400, 3)
  res  <- as.POSIXct(secs, origin = "1970-01-01", tz = "UTC")

  if (identical(tz, "UTC"))
    return(res)

  # same clock time in tz
  as.POSIXct(format(res, "%Y-%m-%d %H:%M:%OS3"), tz = tz)
}


#' @noRd
# Excel serial -> days since 1970-01-01 (fractional), NA for invalid serials
.xlSerialDays <- function(x, xl1904) {

  if (!is.numeric(x))
    stop("'x' must be numeric", call. = FALSE)
  if (!is.logical(xl1904) || length(xl1904) != 1L || is.na(xl1904))
    stop("'xl1904' must be TRUE or FALSE", call. = FALSE)

  x <- as.numeric(x)
  bad <- !is.na(x) & (x < 0 | (!xl1904 & x >= 60 & x < 61))
  if (any(bad)) {
    warning("invalid Excel serial dates set to NA ",
            "(negative, or 60, the non-existent 1900-02-29)", call. = FALSE)
    x[bad] <- NA
  }

  if (xl1904)
    # 1904-01-01 is day -24107 relative to 1970-01-01
    return(x - 24107)

  # 1899-12-30 is day -25569; serials below 60 count from 1899-12-31
  ifelse(x < 60, x - 25568, x - 25569)
}
