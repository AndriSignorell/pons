

# ================================================================
# Word session state (internal)
# ================================================================

.wrd_env <- new.env(parent = emptyenv())
.wrd_env$default <- NULL



# ================================================================
# Public API
# ================================================================


#' Create a New Word Session
#'
#' Starts a new Microsoft Word instance via RDCOMClient and creates
#' an empty document. The created instance is registered as the
#' current default Word session.
#'
#' @param visible Logical; whether the Word application should be visible.
#'
#' @return A Word COM object of class \code{"COMIDispatch"}.
#'
#' @details
#' The function initializes a Word application and ensures that at least
#' one document is open. The instance is stored internally and can be
#' accessed by other helper functions.
#'
#' @examples
#' \dontrun{
#' wrd <- newWrd()
#' }
#'

#' @export
newWrd <- function(visible = TRUE) {
  
  wrd <- .createCOMApp("Word.Application", visible = visible)
  wrd[["Visible"]] <- visible
  
  wrd[["Documents"]]$Add()
  
  # print(class(wrd))
  # print(wrd)
   
  setWrd(wrd)
  wrd
}




#' Set Current Word Session
#'
#' Registers a Word COM object as the current default session.
#'
#' @param wrd A Word COM object (class \code{"COMIDispatch"}).
#'
#' @return Invisibly returns \code{wrd}.
#'
#' @export
 
setWrd <- function(wrd) {
  
  if (!.isCOM(wrd)) {
    stop("Invalid Word COM object", call. = FALSE)
  }
  .wrd_env$default <- wrd
  invisible(wrd)
}




#' Get Current Word Session
#'
#' Retrieves the current Word COM object. If no valid session exists,
#' a new one can be created.
#'
#' @param create Logical; if \code{TRUE}, a new Word instance is created
#'   when none is available.
#'
#' @return A Word COM object or \code{NULL}.
#'

#' @export
getWrd <- function(create = TRUE) {
  
  # an instance found is a target to write to: it gets a document
  wrd <- .findWrd()
  if (!is.null(wrd)) {
    .ensureDoc(wrd)
    return(wrd)
  }
  
  # neue Instanz erstellen
  if (create) {
    wrd <- newWrd()
    return(wrd)
  }
  
  NULL
}




#' Temporarily Use a Word Session
#'
#' Evaluates an expression using a specified Word session as the default.
#'
#' @param wrd A Word COM object.
#' @param expr An expression to evaluate.
#'
#' @return The result of the evaluated expression.
#'
#' @examples
#' \dontrun{
#' withWrd(newWrd(), {
#'   toWrd("Hello")
#' })
#' }
#'

#' @export
withWrd <- function(wrd, expr) {
  
  old <- .wrd_env$default
  on.exit(.wrd_env$default <- old, add = TRUE)
  
  .wrd_env$default <- wrd
  
  eval.parent(substitute(expr))
}




#' Close Word Session
#'
#' Closes the current Word session and optionally saves open documents.
#'
#' @param save logical. With `FALSE` (default) Word quits without saving
#'   and without asking; changes in unsaved documents are lost. With `TRUE`
#'   all documents with changes are saved without asking.
#' @return Invisibly returns \code{NULL}.
#'
#' @details
#' \code{closeWrd()} quits the whole Word application of the session -
#' also an instance the user had started and that \code{getWrd()} took over -
#' with all its open documents, not only those written from R.
#'

#' @export
closeWrd <- function(save = FALSE) {
  
  if (!is.logical(save) || length(save) != 1L || is.na(save))
    stop("'save' must be TRUE or FALSE", call. = FALSE)
  
  wrd <- .wrd_env$default
  
  if (.isValidWrd(wrd)) {
    # WdSaveOptions: -1 wdSaveChanges, 0 wdDoNotSaveChanges
    wrd$Quit(SaveChanges = if (save) -1L else 0L)
  }
  
  .wrd_env$default <- NULL
  
  invisible(NULL)
}




# ================================================================
# Internal helpers
# ================================================================

#' @keywords internal
# The Word instance to use, without touching its documents: the session's
# default, else a running instance (which becomes the default), else NULL.
# wrdOpen() uses this directly, so that opening a file in a running Word
# without documents does not add an empty one first.
.findWrd <- function() {
  
  .requireCOM()
  
  # 1. vorhandene Session prüfen
  wrd <- .wrd_env$default
  if (.isValidWrd(wrd))
    return(wrd)
  
  # 2. versuchen, bestehende Word-Instanz zu holen
  wrd <- tryCatch(
    RDCOMClient::getCOMInstance("Word.Application", force = FALSE),
    error = function(e) NULL
  )
  if (.isValidWrd(wrd)) {
    setWrd(wrd)
    return(wrd)
  }
  
  NULL
}


.createCOMApp <- function(app, visible = NULL) {
  
  .requireCOM()
  
  # existing = FALSE: a new instance, never the user's running one
  obj <- RDCOMClient::COMCreate(app, existing = FALSE)
  
  if (!inherits(obj, c("COMIDispatch", "COMObject"))) {
    stop(sprintf("Failed to create COM object: %s", app), call. = FALSE)
  }
  
  if (!is.null(visible)) {
    obj[["Visible"]] <- visible
  }
  
  obj
}



# Windows and RDCOMClient (in Suggests) are required for every Office call
#' @keywords internal
.requireCOM <- function() {
  
  if (.Platform$OS.type != "windows")
    stop("pons needs Windows: the Office interface runs over COM",
         call. = FALSE)
  
  if (!requireNamespace("RDCOMClient", quietly = TRUE))
    stop("package 'RDCOMClient' is required, install it with\n",
         "  install.packages(\"RDCOMClient\", ",
         "repos = \"http://www.omegahat.net/R\")\n",
         "or, for R >= 4.6, the patched version with\n",
         "  remotes::install_github(\"AndriSignorell/RDCOMClient@r46-unicode\")",
         call. = FALSE)
  
  # Exception to the rule of not attaching packages (design rules 2.4):
  # RDCOMClient's methods for `$` and `[[` on COM objects are found only
  # with the package on the search path in the versions in use. To be
  # checked under Windows whether loading the namespace suffices.
  if (!"package:RDCOMClient" %in% search()) {
    attachNamespace("RDCOMClient")
  }
  
  invisible(TRUE)
}




#' @keywords internal
.resolveWrd <- function(wrd) {
  # the dry run of toWrd(bookmark = ) ends here, before Word is touched
  if (inherits(wrd, "ponsDryRun"))
    stop(structure(class = c("ponsDryRunDone", "condition"),
                   list(message = "dry run done", call = NULL)))
  if (missing(wrd) || is.null(wrd)) {
    getWrd()
  } else {
    wrd
  }
}


#' @keywords internal
# stand-in for Word in the dry run of .wrdPrepareOutput()
.wrdDryRun <- function() structure(list(), class = "ponsDryRun")


.isCOM <- function(x) {
  inherits(x, c("COMIDispatch", "COMObject"))
}


#' @keywords internal
.isValidWrd <- function(wrd) {
  if (is.null(wrd)) return(FALSE)
  
  tryCatch({
    wrd[["Name"]]   # einfacher COM call
    TRUE
  }, error = function(e) FALSE)
}



#' @keywords internal
.ensureDoc <- function(wrd) {
  if (wrd[["Documents"]]$Count() == 0) {
    wrd[["Documents"]]$Add()
  }
}
