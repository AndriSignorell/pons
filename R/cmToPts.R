
#' Convert Between Centimeters and Points
#'
#' Converts numeric values between centimeters (cm) and typographic points
#' (pt), the unit Word and Excel use for sizes, indents and spacing.
#'
#' @param x a numeric vector.
#'
#' @details
#' A point is 1/72 inch and an inch 2.54 cm, so
#' \deqn{1\ \mathrm{cm} = \frac{72}{2.54}\ \mathrm{pt} \approx 28.3465\ \mathrm{pt}.}
#'
#' @name cm_pts_conversion
#'
#' @return
#' A numeric vector of the same length as \code{x}, converted to the
#' corresponding unit.
#'
#' @examples
#' cmToPts(1)
#' ptsToCm(72)     # one inch
#'
#' @export
#' @rdname cm_pts_conversion
cmToPts <- function(x) x * 72 / 2.54


#' @export
#' @rdname cm_pts_conversion
ptsToCm <- function(x) x * 2.54 / 72
