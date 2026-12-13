
#' Insert Content into Microsoft Word
#'
#' Inserts content into an active Microsoft Word document via RDCOMClient.
#' The function supports different input types and dispatches methods based
#' on the class of \code{x}.
#'
#' @param x Object to be written to Word. Supported types include character
#'   vectors and arbitrary objects (converted via \code{capture}-like behavior).
#' @param font Optional font specification (list or object of class \code{"font"}).
#'   \code{"fix"} is the format for R output: for text the paragraph style
#'   \code{"R Output"}, for tables its font, see Fixed format.
#' @param ... Additional arguments passed to methods. A \code{bookmark}
#'   argument is handled by the generic for all methods, see Bookmarks.
#' @param wrd A Word COM object. Defaults to the last active Word instance.
#'
#' @return Invisibly the result of the method, with \code{bookmark} the
#'   bookmark name.
#'
#' @section Fixed format:
#' Text written with \code{font = "fix"}, e.g. printed R output, gets the
#' paragraph style \code{"R Output"}. If the document (or its template)
#' has a style of that name, it is used as it is, so it can be designed in
#' Word. Otherwise it is created as Consolas 10 pt, line spacing 1.25, no
#' space before and after, without spell checking. Name and defaults can be
#' changed, also partially:
#' \preformatted{
#' options(pons.fixstyle = list(name = "R Output", font = "Consolas",
#'                              size = 10, line = 1.25, before = 0,
#'                              after = 0))
#' }
#'
#' @section Bookmarks:
#' With \code{bookmark = "name"} the output is enclosed in a Word bookmark.
#' If the bookmark already exists in the document, its content (text and
#' tables) is replaced in place. Re-running the same call, e.g. the whole
#' analysis script, thus updates the report instead of appending to it.
#' \code{bookmark = TRUE} creates a new name (\code{"bmt"}, for plots
#' \code{"bmp"}, followed by 9 digits), returned invisibly. The digits are
#' drawn with the random number generator of the session (the RNG state
#' thus changes); a name already in the document is drawn anew, so that a
#' generated name never replaces existing content. Names must start with a
#' letter and consist of at most 40 letters, digits and underscores.
#'
#' Arguments are checked and plots rendered before an existing bookmark is
#' cleared. Clearing and writing form one undo step in Word (2010 and
#' later); if writing fails, the step is undone.
#'
#' @details
#' The function inserts text into the current selection of a Word document.
#' Character input is inserted directly, while other objects are first converted
#' to text using an internal capture mechanism.
#'
#' Formatting options such as paragraph style, font, and bullet lists can be
#' applied via method-specific arguments.
#'
#' @examples
#' \dontrun{
#' toWrd("Hello World")
#' toWrd(1:10)
#' toWrd(c("Line 1", "Line 2"), bullet = TRUE)
#'
#' # updatable output: the second call replaces the first table
#' toWrd(head(mtcars), bookmark = "bmtCars")
#' toWrd(tail(mtcars), bookmark = "bmtCars")
#' }
#'
#' @export
toWrd <- function(x, font = NULL, ..., wrd = NULL) {

  # bookmark is handled here once for all methods: call the generic again
  # without it, enclose the output and replace an existing bookmark
  dots <- list(...)
  if (!is.null(dots[["bookmark"]])) {
    args <- c(list(x), if (!missing(font)) list(font = font),
              dots[names(dots) != "bookmark"])
    prefix <- if (inherits(x, .wrdPlotClasses)) "bmp" else "bmt"
    return(.toWrdBookmark(args, dots[["bookmark"]], prefix = prefix, wrd = wrd))
  }

  UseMethod("toWrd")
}

#' @rdname toWrd
#' @method toWrd summaryDefault
#' @export
toWrd.summaryDefault <- function(x, font = NULL, ..., wrd = NULL) {
  # summary() of a vector inherits from "table", but is printed output
  toWrd.default(x, font = font, ..., wrd = wrd)
}

#' @rdname toWrd
#' @method toWrd default
#' @export
toWrd.default <- function(x, font = NULL, newpara = TRUE, ..., wrd = NULL) {
  
  # printed output is a block of its own: end it with a paragraph mark
  toWrd.character(x = .captOut(x), font = font, newpara = newpara, ...,
                  wrd = wrd)
}


#' @param para paragraph format
#' @param style style template name
#' @param bullet for bullet style
#' @details Text: the elements of a character vector become paragraphs;
#'   the last one ends with a paragraph mark only with \code{newpara = TRUE}
#'   (or a final \code{"\\n"}), so that text can be continued. Printed
#'   output (the default method) always ends with one.
#' @rdname toWrd
#' @method toWrd character
#' @export
toWrd.character <- function(x, font = NULL, para = NULL, 
                            style = NULL, bullet = FALSE, newpara = FALSE,
                            ..., wrd = NULL) {
  
  # checked before Word is resolved, i.e. within the dry run of
  # toWrd(bookmark = )
  .checkFlag(newpara, "newpara")
  .checkFlag(bullet, "bullet")

  # "fix" is the paragraph style "R Output" (see options(pons.fixstyle))
  fix  <- identical(font, "fix")
  font <- if (fix) NULL else .wrdFontSpec(font)
  wrd  <- .resolveWrd(wrd)
  if (fix && is.null(style)) style <- .wrdFixStyle(wrd)
  
  txt <- paste(x, collapse = "\n")
  if (newpara) txt <- paste0(txt, "\n")
  .wrdInsertAfter(txt, wrd = wrd)
  
  if (!is.null(style))
    wrdStyle(wrd) <- style
  
  if (!is.null(para))
    wrdPara(wrd) <- para
  

  if(!is.null(font)){
    currfont <- wrdFont(wrd)
    wrdFont(wrd) <- font
    on.exit(wrdFont(wrd) <- currfont)
  }
  
  if(bullet)
    wrd[["Selection"]]$Range()$ListFormat()$ApplyBulletDefault()
  
  wrd[["Selection"]]$Collapse(Direction=pons::wdConst$wdCollapseEnd)
  
  invisible()
  
}



# == internal helper functions =============================================

#' @noRd
.fixStyleSpec <- function() {
  # the "fix" format: defaults, partially overridden by options(pons.fixstyle)
  utils::modifyList(
    list(name = "R Output", font = "Consolas", size = 10,
         line = 1.25, before = 0, after = 0),
    as.list(.getOptionLocal("fixstyle", list())))
}


#' @noRd
.wrdFixStyle <- function(wrd) {
  # the paragraph style for font = "fix": an existing style of that name
  # (e.g. from the document template) is used as it is, else it is created
  # from .fixStyleSpec()
  spec   <- .fixStyleSpec()
  styles <- wrd[["ActiveDocument"]][["Styles"]]
  found  <- tryCatch({ styles$Item(spec$name); TRUE },
                     error = function(e) FALSE)
  if (!found) {
    st <- styles$Add(Name = spec$name, Type = pons::wdConst$wdStyleTypeParagraph)
    st[["BaseStyle"]]  <- pons::wdConst$wdStyleNormal
    st[["NoProofing"]] <- TRUE                 # no spell checking of code
    fnt <- st[["Font"]]
    fnt[["Name"]] <- spec$font
    fnt[["Size"]] <- spec$size
    .wrdSpacing(st[["ParagraphFormat"]],
                c(before = spec$before, after = spec$after, line = spec$line))
  }
  spec$name
}


#' @noRd
.wrdFontSpec <- function(font, default = NULL) {
  # font as list(name, size, ...): "fix" is the fixed width font, NULL the
  # default; checked before anything is written to Word
  if (is.null(font)) return(default)
  if (identical(font, "fix")) {
    spec <- .fixStyleSpec()
    return(structure(list(name = spec$font, size = spec$size), class = "font"))
  }
  if (!is.list(font))
    stop('font must be a list(name = , size = ), "fix" or NULL', call. = FALSE)
  font
}



#' @noRd
.toWrdBookmark <- function(args, bookmark, prefix = "bmt", wrd) {

  name <- .wrdBookmarkName(bookmark, prefix)

  # Everything that can fail without Word is done before the document is
  # touched: arguments are checked and plots rendered. An invalid font or a
  # failing plot cleared the old content of the bookmark first.
  out <- .wrdPrepareOutput(args, writer = toWrd)
  on.exit(out$cleanup(), add = TRUE)

  wrd  <- .resolveWrd(wrd)
  doc  <- wrd[["ActiveDocument"]]
  bms  <- doc[["Bookmarks"]]

  # A generated name must be free: only an explicitly named bookmark may
  # replace existing content. The candidates come from the RNG of the
  # session (see Bookmarks in ?toWrd).
  if (isTRUE(bookmark))
    name <- .wrdFreeBookmarkName(name, prefix, bms)

  # read before the undo step starts: nothing is changed up to here
  replace <- !isTRUE(bookmark) && bms$Exists(name)

  # Clearing and writing form one undo step in Word (2010 and later): if
  # writing fails, the step is undone and the old content is back. Undo
  # only once the document has been changed - an empty undo step would
  # take back the user's last action instead. Clearing reports each
  # deletion that succeeded; for the writing, which runs in the methods,
  # the length of the document tells. If it cannot be read, no change is
  # assumed: an unjustified undo would take back the user's last action.
  undo     <- .wrdUndoStart(wrd, "pons: toWrd")
  changed  <- FALSE
  writing  <- FALSE
  ok       <- FALSE
  docEnd   <- .wrdDocEnd(doc)
  on.exit(.wrdUndoEnd(undo, doc, rollback = !ok &&
                        (changed || (writing && .wrdDocChanged(doc, docEnd)))),
          add = TRUE)

  # existing bookmark: clear its content, write at its position
  if (replace) {
    rng <- bms$Item(name)[["Range"]]
    .wrdClearRange(rng, onChange = function() changed <<- TRUE)
    rng$Select()
  }

  sel <- wrd[["Selection"]]
  sel$Collapse(Direction = pons::wdConst$wdCollapseEnd)
  start <- sel[["Start"]]

  writing <- TRUE
  res <- out$insert(wrd)

  # the methods leave the cursor collapsed behind their output
  end <- wrd[["Selection"]][["Start"]]
  bms$Add(name, doc$Range(start, end))

  ok <- TRUE
  invisible(structure(name, result = res))
}


#' @noRd
.wrdPrepareOutput <- function(args, writer = toWrd) {
  # The output of toWrd(), prepared up to the point where Word is needed:
  # a function insert(wrd) that writes it, and cleanup() for temporary
  # files. Plots are rendered here. All other output goes through a dry
  # run: the method runs with a stand-in for Word and stops at its first
  # Word access (.resolveWrd()); by then the methods have checked their
  # arguments and built their content, so that an invalid argument fails
  # before the bookmark is cleared.
  x <- args[[1L]]
  if (!is.null(args[["font"]]) && !identical(args[["font"]], "fix"))
    .wrdFontSpec(args[["font"]])

  if (inherits(x, .wrdPlotClasses)) {
    pic <- do.call(.wrdPreparePicture, args)
    return(list(insert  = function(wrd) .wrdInsertPicture(pic, wrd = wrd),
                cleanup = function() unlink(pic$file)))
  }

  tryCatch(
    do.call(writer, c(args, list(wrd = .wrdDryRun()))),
    ponsDryRunDone = function(cnd) invisible()
  )

  list(insert  = function(wrd) do.call(writer, c(args, list(wrd = wrd))),
       cleanup = function() invisible())
}


#' @noRd
.wrdFreeBookmarkName <- function(name, prefix, bms, tries = 100L) {
  # redraw a generated name while it is taken
  for (i in seq_len(tries)) {
    if (!bms$Exists(name))
      return(name)
    name <- .wrdBookmarkName(TRUE, prefix)
  }
  stop("no free bookmark name found", call. = FALSE)
}


#' @noRd
.wrdUndoStart <- function(wrd, label) {
  # Word's UndoRecord (Word 2010+); NULL where there is none (older Word,
  # test doubles)
  ur <- tryCatch(wrd[["UndoRecord"]], error = function(e) NULL)
  if (!.isCOM(ur))
    return(NULL)
  ok <- tryCatch({ ur$StartCustomRecord(label); TRUE },
                 error = function(e) FALSE)
  if (ok) ur
}


#' @noRd
.wrdUndoEnd <- function(ur, doc, rollback = FALSE) {
  if (is.null(ur))
    return(invisible())
  try(ur$EndCustomRecord(), silent = TRUE)
  if (rollback)
    try(doc$Undo(1L), silent = TRUE)
  invisible()
}


#' @noRd
.wrdBookmarkName <- function(bookmark, prefix = "bmt") {
  # the prefix tells the RStudio addins the type: "bmt" text, "bmp" plot
  if (isTRUE(bookmark))
    bookmark <- paste0(prefix, paste(sample(0:9, 9L, replace = TRUE),
                                     collapse = ""))
  # Word: starts with a letter, max. 40 letters, digits or underscores
  if (!is.character(bookmark) || length(bookmark) != 1L || is.na(bookmark) ||
      !grepl(.bookmarkNamePattern, bookmark))
    stop("bookmark must be TRUE or a name starting with a letter, with at ",
         "most 40 letters, digits and underscores", call. = FALSE)
  bookmark
}


#' @noRd
.wrdClearRange <- function(rng, onChange = function() NULL) {
  # Range$Delete() empties table cells but leaves the table, so delete the
  # tables first (from the last), then the remaining text. onChange() is
  # called after each deletion that succeeded.
  tabs <- rng[["Tables"]]
  for (i in rev(seq_len(tabs[["Count"]]))) {
    tabs$Item(i)$Delete()
    onChange()
  }
  # a collapsed range would delete the following character
  if (rng[["End"]] > rng[["Start"]]) {
    rng$Delete()
    onChange()
  }
  invisible()
}


#' @noRd
.wrdDocEnd <- function(doc) {
  tryCatch(doc[["Content"]][["End"]], error = function(e) NULL)
}


#' @noRd
.wrdDocChanged <- function(doc, before) {
  after <- .wrdDocEnd(doc)
  !is.null(before) && !is.null(after) && !identical(after, before)
}


#' @noRd
.checkFlag <- function(x, name) {
  if (!is.logical(x) || length(x) != 1L || is.na(x))
    stop(gettextf("'%s' must be TRUE or FALSE", name), call. = FALSE)
  invisible(x)
}


#' @noRd
.wrdInsertAfter <- function(x, wrd){

  # insert at the selection and return the inserted range (selected).
  # Unicode safe with RDCOMClient >= r46-unicode, older versions appended
  # garbage characters after non-ASCII text.
  wrd[["Selection"]]$InsertAfter(paste(x, collapse = "\n"))
  invisible(wrd[["Selection"]]$Range())
}
