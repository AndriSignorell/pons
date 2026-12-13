
#' @param method the procedure for the coefficient intervals, either
#'   \code{"profile"} (profile likelihood, the default of \code{confint.glm})
#'   or \code{"wald"}
#' @param exponentiate logical; if \code{TRUE}, the estimates and their
#'   interval bounds are additionally reported on the exponentiated scale
#'   (odds ratios for a logit link, rate ratios for a log link)
#'
#' @rdname xlView
#' @export
xlView.glm <- function(x,
                       sheet = NULL,
                       conf.level = NA,
                       method = c("profile", "wald"),
                       exponentiate = FALSE,
                       anova = FALSE,
                       fitted = FALSE,
                       autofit = TRUE,
                       gap = 2L,
                       xl = NULL,
                       ...) {

  if (is.null(sheet)) {
    sheet <- deparse(substitute(x))[1L]
  }

  method <- match.arg(method)

  res <- list(
    Model = c(
      Call = paste(deparse(x$call), collapse = " "),
      Family = x$family$family,
      Link = x$family$link
    ),
    Coefficients = .glmCoefBlock(
      x,
      conf.level = conf.level,
      method = method,
      exponentiate = exponentiate
    ),
    "Model fit" = .glmFitBlock(x)
  )

  if (anova) {

    # deviance differences are chi squared only where the dispersion is fixed
    test <- if (.hasFixedDispersion(x)) "Chisq" else "F"

    res[[paste0("Analysis of deviance (", test, ")")]] <-
      as.data.frame(stats::anova(x, test = test))
  }

  if (fitted) {
    fit <- .unpaddedFit(x)
    res[["Data"]] <- .modelDataBlock(x,
      .fitted        = stats::fitted(fit),
      .eta           = stats::predict(fit, type = "link"),
      .residDeviance = stats::residuals(fit, type = "deviance"),
      .residPearson  = stats::residuals(fit, type = "pearson"))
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


#' Coefficient table, optionally with intervals and on the exponentiated scale
#'
#' @keywords internal
#' @noRd
.glmCoefBlock <- function(x,
                          conf.level = NA,
                          method = "profile",
                          exponentiate = FALSE) {

  cf <- stats::coef(summary(x))

  if (!is.na(conf.level)) {

    ci <- switch(
      method,
      profile = suppressMessages(stats::confint(x, level = conf.level)),
      wald = stats::confint.default(x, level = conf.level)
    )

    # a single coefficient comes back as a plain vector
    if (is.null(dim(ci))) {
      ci <- matrix(ci, nrow = 1L,
                   dimnames = list(names(stats::coef(x)), NULL))
    }

    ci <- ci[match(rownames(cf), rownames(ci)), , drop = FALSE]

    colnames(ci) <- c("lci", "uci")

    cf <- cbind(cf, ci)
  }

  if (exponentiate) {

    cols <- intersect(c("Estimate", "lci", "uci"), colnames(cf))

    ex <- exp(cf[, cols, drop = FALSE])

    colnames(ex) <- paste0("exp(", cols, ")")

    cf <- cbind(cf, ex)
  }

  cf
}




#' One-number summaries of the fit, as a named vector
#'
#' @keywords internal
#' @noRd
.glmFitBlock <- function(x) {

  s <- summary(x)

  z <- c(
    # the observations used: with na.exclude the residuals are padded
    n = stats::nobs(x),
    "df (null)" = x$df.null,
    "df (residual)" = x$df.residual,
    "null deviance" = x$null.deviance,
    "residual deviance" = x$deviance,
    dispersion = s$dispersion
  )

  # overall likelihood ratio test, only with a fixed dispersion
  if (.hasFixedDispersion(x)) {

    lr <- x$null.deviance - x$deviance
    df <- x$df.null - x$df.residual

    if (df > 0L) {

      z <- c(
        z,
        "LR chisq" = lr,
        "LR df" = df,
        "p value" = stats::pchisq(lr, df, lower.tail = FALSE)
      )
    }
  }

  c(
    z,
    .glmPseudoR2(x),
    AIC = stats::AIC(x),
    BIC = stats::BIC(x)
  )
}




#' Pseudo R squared measures from the log likelihoods
#'
#' The null model is refitted, so this is computed from the log likelihoods and
#' not from the deviance ratio, which coincides with McFadden's measure only
#' where the saturated log likelihood vanishes.
#'
#' @keywords internal
#' @noRd
.glmPseudoR2 <- function(x) {

  # Likelihood based pseudo R2 against the null model on the same
  # observations. The null model is fitted from what the model used -
  # response, prior weights and offset - not by re-evaluating the call:
  # update(x, . ~ 1, data = model.frame(x)) applied 'subset' a second time
  # to the already filtered rows.
  nm <- c("McFadden R2", "Cox-Snell R2", "Nagelkerke R2")

  l1 <- as.numeric(stats::logLik(x))
  l0 <- as.numeric(stats::logLik(.glmNullFit(x)))

  # no likelihood (quasi families): not available
  if (!is.finite(l1) || !is.finite(l0))
    return(stats::setNames(rep(NA_real_, 3L), nm))

  n <- stats::nobs(x)

  coxSnell <- 1 - exp((2 / n) * (l0 - l1))

  stats::setNames(
    c(1 - l1 / l0, coxSnell, coxSnell / (1 - exp((2 / n) * l0))),
    nm)
}


# The null model of a glm (intercept only, or offset only for a model
# without intercept), fitted to the model's own response, weights and
# offset, with the same family. Response and weights come from the model
# frame as glm() took them (factor, two-column matrix, original weights),
# so that the family initialises them the same way; x$y would be missing
# with glm(y = FALSE), and with x$prior.weights a grouped binomial response
# would be weighted twice.
.glmNullFit <- function(x) {
  mf  <- stats::model.frame(x)
  y   <- stats::model.response(mf, "any")
  w   <- stats::model.weights(mf)
  n   <- NROW(y)
  int <- attr(stats::terms(x), "intercept") > 0L
  X   <- matrix(1, nrow = n, ncol = as.integer(int),
                dimnames = list(NULL, if (int) "(Intercept)"))
  fit <- stats::glm.fit(X, y, weights = w %||% rep.int(1, n),
                        offset = x$offset,
                        family = x$family,
                        control = x$control %||% stats::glm.control())
  fit$family <- x$family
  class(fit) <- c("glm", "lm")
  fit
}




#' Is the dispersion fixed by the family, rather than estimated?
#'
#' @keywords internal
#' @noRd
.hasFixedDispersion <- function(x) {
  x$family$family %in% c("binomial", "poisson")
}
