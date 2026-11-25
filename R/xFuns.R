

#' RStudio Addins
#'
#' Functions behind the RStudio addins of pons, called from the Addins menu
#' with code selected in the editor. They are not meant to be called
#' directly.
#'
#' * `xtoWrd()`: sends the result of the selected code to Word.
#' * `xxlView()`: shows the selected object in Excel.
#' * `xtoWrdBookmark()`, `xtoWrdPlotBookmark()`: send the result of the
#'   selected code, resp. the plot it draws, to Word, enclosed in a
#'   bookmark, and prefix the code in the editor with the bookmark name.
#' * `xupdateBookmark()`: refills a bookmark from the selected bookmarked
#'   code.
#' * `xrecreateBookmark()`: creates the bookmark at the current position in
#'   Word if it is missing, then refills it.
#' * `dlgBookmark()`: a dialog listing the bookmarks of the active
#'   document, to go to or delete them.
#'
#' @return `NULL`, invisibly; called for their side effects.
#'
#' @seealso [toWrd()], [xlView()], [wrdBookmark()], [xlImport()]
#'
#' @keywords internal
#' @name pons-addins
NULL


#' @rdname pons-addins
#' @export
xxlView <- function()  .execFunction("pons::xlView")


#' @rdname pons-addins
#' @export
xtoWrd <- function()  .execFunction("pons::toWrd")




# == internal helper functions =================================================

.execFunction <- function(FUN) {
  
  
  if (!rstudioapi::isAvailable()) {
    stop("RStudio API not available.")
  }
  
  sel <- rstudioapi::getActiveDocumentContext()$
    selection[[1]]$text
  
  if (nzchar(sel)) {
    rstudioapi::sendToConsole(
      sprintf("%s(%s)", FUN, sel),
      execute = TRUE,
      focus = FALSE
    )
  } else {
    message("No selection!")
  }
}


