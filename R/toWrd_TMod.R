#' @param naForm,output for \code{TMod} tables (\code{alloy::tMod()}):
#'   passed to its \code{format()} method, as is \code{digits}.
#'   \code{output} is \code{"default"} for the main model statistics or
#'   \code{"extended"} for all of them; \code{NULL} (default) uses the value
#'   given to \code{tMod()}.
#' @details \code{TMod} tables: the coefficients and, separated by a rule,
#'   the model statistics, all model columns aligned at the decimal point.
#'   The header of the first column is \code{rowtitle}.
#' @param labels row labels for \code{TMod} tables and for the row names of
#'   matrices and tables: a named character vector \code{c(name = "label")}
#'   (names not found are left as they are, unused labels are ignored, so one
#'   map can serve several tables), or a function taking and returning the
#'   names. For \code{TMod} it applies to coefficients and statistics.
#' @rdname toWrd
#' @method toWrd TMod
#' @export
toWrd.TMod <- function(x, font = list(name = "Arial Narrow", size = 10),
                       digits = 3, naForm = "-", output = NULL,
                       rowtitle = "", labels = NULL, ..., wrd = NULL) {

  wrd <- .resolveWrd(wrd)

  # same content as print(), the formatting lives in alloy:::format.TMod
  f <- format(x, digits = digits, naForm = naForm, output = output)
  if (!is.list(f) || !all(c("coef", "stats") %in% names(f)))
    stop("format() for TMod objects not found: alloy >= the version ",
         "providing format.TMod() is required")

  d <- rbind(f$coef, f$stats)
  d[[1L]] <- .relabel(d[[1L]], labels)
  names(d)[1L] <- rowtitle

  tab <- toWrd.data.frame(d, font = font, ..., wrd = wrd)

  # rule between coefficients and statistics (row 1 is the header)
  if (nrow(f$stats))
    .wrdBorder(tab$Rows(nrow(f$coef) + 2L), -1L)  # wdBorderTop

  invisible(tab)
}
