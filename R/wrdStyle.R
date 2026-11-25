


#' Get or Set the Paragraph Style in Word
#'
#' Reads the style of the current selection in Word, or applies a style to
#' the paragraphs of the selection.
#'
#' @param wrd a Word COM object, by default the current session, see
#'   [getWrd()]. For the replacement form a variable holding it.
#' @param value the style, either its name as shown in Word, e.g.
#'   `"Quote"`, or a built-in style constant from [wdConst], e.g.
#'   `wdConst$wdStyleHeading2`, which works whatever the language of Word.
#'
#' @return `wrdStyle()` returns the local name of the style.
#'
#' @seealso [wrdHeading()], [wrdFont()], [wrdPara()]
#'
#' @examples
#' \dontrun{
#' wrd <- getWrd()
#' wrdStyle(wrd)
#' wrdStyle(wrd) <- wdConst$wdStyleNormal
#' }
#'
#' @export
wrdStyle <- function (wrd = NULL) {
  
  wrdSel <- .resolveWrd(wrd)[["Selection"]]
  wrdStyle <- wrdSel[["Style"]][["NameLocal"]]
  
  return(wrdStyle)
}


#' @rdname wrdStyle
#' @export
`wrdStyle<-` <- function (wrd, value) {
  wrdSel <- wrd[["Selection"]][["Paragraphs"]]
  wrdSel[["Style"]] <- value
  
  return(wrd)
  
}

