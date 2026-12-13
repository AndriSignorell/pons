


#' Get or Set the Font in Word
#'
#' Reads or sets the font of the current selection in Word.
#'
#' @param wrd a Word COM object, by default the current session, see
#'   [getWrd()]. For the replacement form a variable holding it.
#' @param value a list with any of the elements `name`, `size`, `bold`,
#'   `italic` and `color` (a `wdColor` constant from [wdConst]). Elements
#'   left out are not changed.
#'
#' @return `wrdFont()` returns a list of class `"font"` with the elements
#'   `name`, `size`, `bold`, `italic` and `color`.
#'
#' @seealso [wrdPara()], [wrdStyle()], [toWrd()] with its `font` argument
#'
#' @examples
#' \dontrun{
#' wrd <- getWrd()
#' old <- wrdFont(wrd)
#' wrdFont(wrd) <- list(name = "Arial", size = 12, bold = TRUE)
#' toWrd("Bold Arial text.")
#' wrdFont(wrd) <- old
#' }
#'
#' @export
wrdFont <- function(wrd = NULL) {
  
  # the font at the current position
  
  sel <- .resolveWrd(wrd)[["Selection"]]
  font <- sel[["Font"]]
  
  currfont <- list(
    name = font[["Name"]] ,
    size = font[["Size"]] ,
    bold = font[["Bold"]] ,
    italic = font[["Italic"]],
    color = setNamesX(font[["Color"]], names(which(
      pons::wdConst==font[["Color"]] & grepl("wdColor", names(pons::wdConst)))))
  )
  
  class(currfont) <- "font"
  return(currfont)
  
}


#' @rdname wrdFont
#' @export
`wrdFont<-` <- function(wrd, value){
  
  sel <- wrd[["Selection"]]
  font <- sel[["Font"]]
  
  # set the new font
  if(!is.null(value$name)) font[["Name"]] <- value$name
  if(!is.null(value$size)) font[["Size"]] <- value$size
  if(!is.null(value$bold)) font[["Bold"]] <- value$bold
  if(!is.null(value$italic)) font[["Italic"]] <- value$italic
  if(!is.null(value$color)) font[["Color"]] <- value$color
  
  return(wrd)
  
}



