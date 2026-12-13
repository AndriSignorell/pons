
#' @param conf.level confidence level for the coefficient intervals, or
#'   \code{NA} (default) to omit them
#' @param anova logical; if \code{TRUE}, the sequential analysis of variance
#'   table is appended
#' @param fitted logical; if \code{TRUE}, the model frame together with fitted
#'   values and residuals is appended
#'
#' @rdname xlView
#' @export
xlView.lm <- function(x,
                      sheet = NULL,
                      conf.level = NA,
                      anova = FALSE,
                      fitted = FALSE,
                      autofit = TRUE,
                      gap = 2L,
                      xl = NULL,
                      ...) {

  if (is.null(sheet)) {
    sheet <- deparse(substitute(x))[1L]
  }

  res <- list(
    Call = paste(deparse(x$call), collapse = " "),
    Coefficients = .lmCoefBlock(x, conf.level = conf.level),
    "Model fit" = .lmFitBlock(x)
  )

  if (anova) {
    res[["Analysis of variance"]] <- as.data.frame(stats::anova(x))
  }

  if (fitted) {
    fit <- .unpaddedFit(x)
    res[["Data"]] <- .modelDataBlock(x,
      .fitted = stats::fitted(fit),
      .resid  = stats::resid(fit))
  }

  xlView.list(
    res,
    sheet = sheet,
    rowNames = NA,
    autofit = autofit,
    gap = gap,
    titles = TRUE,
    xl = xl
  )
}




# ================================================================
# Internal helpers
# ================================================================


# The model with its na.action removed: fitted(), residuals() and predict()
# then return one value per row of the model frame. With na.exclude they
# were padded to the rows of the data and did not fit the model frame.
.unpaddedFit <- function(x) {
  x$na.action <- NULL
  x
}


# The model frame with columns appended per observation. Lengths are
# checked, as data.frame() would recycle a divisible length silently.
.modelDataBlock <- function(x, ...) {
  mf   <- stats::model.frame(x)
  cols <- list(...)
  bad  <- lengths(cols) != nrow(mf)
  if (any(bad))
    stop(gettextf("%s do(es) not match the %d rows of the model frame",
                  paste(names(cols)[bad], collapse = ", "), nrow(mf)),
         call. = FALSE)
  do.call(data.frame, c(list(mf), cols,
                        list(check.names = FALSE, stringsAsFactors = FALSE)))
}


#' Coefficient table, optionally with confidence bounds
#'
#' @keywords internal
#' @noRd
.lmCoefBlock <- function(x, conf.level = NA) {

  cf <- stats::coef(summary(x))

  if (!is.na(conf.level)) {

    ci <- stats::confint(x, level = conf.level)

    # confint() drops aliased coefficients, so match by name
    ci <- ci[match(rownames(cf), rownames(ci)), , drop = FALSE]

    colnames(ci) <- c("lci", "uci")

    cf <- cbind(cf, ci)
  }

  cf
}




#' One-number summaries of the fit, as a named vector
#'
#' @keywords internal
#' @noRd
.lmFitBlock <- function(x) {

  s <- summary(x)

  z <- c(
    # the observations used: with na.exclude the residuals are padded
    n = stats::nobs(x),
    "df (model)" = x$rank - attr(stats::terms(x), "intercept"),
    "df (residual)" = x$df.residual,
    sigma = s$sigma,
    "R squared" = s$r.squared,
    "adj. R squared" = s$adj.r.squared
  )

  if (!is.null(s$fstatistic)) {

    f <- s$fstatistic

    z <- c(
      z,
      F = unname(f[1L]),
      df1 = unname(f[2L]),
      df2 = unname(f[3L]),
      # unname(): pf() keeps the name "value" of the F statistic
      "p value" = unname(stats::pf(f[1L], f[2L], f[3L], lower.tail = FALSE))
    )
  }

  c(
    z,
    AIC = stats::AIC(x),
    BIC = stats::BIC(x)
  )
}
