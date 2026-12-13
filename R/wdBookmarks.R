

# ToDo:
# Make Addin xupdateAllBookmarks() to update all bookmark sections



#' @rdname pons-addins
#' @export
xtoWrdBookmark <- function(){
  
  opt <- options(useFancyQuotes = FALSE); on.exit(options(opt))
  
  sel <- rstudioapi::getActiveDocumentContext()$selection[[1]]$text
  if(sel != "") {
    bm <- .evalToWrd(.parseCode(sel), bookmark = TRUE)
    rstudioapi::modifyRange(gettextf("## BookmarkName: %s\n{\n%s}\n", bm, sel))
    
  } else {
    message("No selection!")
  }
}



#' @rdname pons-addins
#' @export
xtoWrdPlotBookmark <- function(){
  
  opt <- options(useFancyQuotes = FALSE); on.exit(options(opt))
  
  sel <- rstudioapi::getActiveDocumentContext()$selection[[1]]$text
  if(sel != "") {
    bm <- .evalToWrd(.parseCode(sel), bookmark = TRUE, plot = TRUE,
                     args = list(width = 15))
    rstudioapi::modifyRange(gettextf("## BookmarkName: %s (width = 15)\n{\n%s}\n", 
                                     bm, sel))
    
  } else {
    message("No selection!")
  }
}



.parseBookmark <- function(sel){
  
  # expected structure of the code (args are optional)
  # ## Bookmark: <bookmarkname> (<args>) { <code> }
  # the bookmarkname must consist of bm(p|t)000000000, p standing for plot, t for text
  # the type of the bookmark must be visible in the name, as 
  # updatebookmark gets nothing else...
  
  # first separate the bookmark name between : and { of the selected text
  bm <- strTrim(regmatches(sel, gregexpr("(?s)(?<=:).*?(?=\\{)", sel, perl=TRUE)))
  
  # split name from args and get the bookmark type
  # greedy to the last ); the arguments are parsed here, once, into a list
  # of expressions (width = 15), never pasted into generated source
  args <- regmatches(bm, gregexpr("(?<=\\().*(?=\\))", bm, perl=TRUE))[[1]]
  args <- if (length(args) > 0 && nzchar(strTrim(args)))
    .parseArgs(args) else list()
  
  bm <- gsub(" .*", "", bm)   # take first word only as name
  bmtype <- substr(bm, 1, 3)
  
  # get the commands between the brackets
  code <- regmatches(sel, gregexpr("(?s)(?<=\\{).*(?=\\})", sel, perl=TRUE))[[1]]
  
  return(list(name=bm, type=bmtype, args=args, code=.parseCode(code)))  
  
}


#' @rdname pons-addins
#' @export
xupdateBookmark <- function(){
  
  
  sel <- rstudioapi::getActiveDocumentContext()$selection[[1]]$text
  
  if(sel != "") {
    
    bm <- .parseBookmark(sel)
    
    with(bm,    
         if(!is.null(pons::wrdBookmark(name = name))){
           .updateBookmark(bm)
           
         } else {
           warning(gettextf("bookmark %s not found", name))
         }
    )    
    
  } else {
    message("No selection!")
  }
  
}


.updateBookmark <- function(bm, wrd = NULL){
  
  if (bm$type == "bmt") {         # text bookmark: toWrd() replaces the content
    .evalToWrd(bm$code, bookmark = bm$name, args = bm$args, wrd = wrd)
    
  } else if (bm$type == "bmp") {  # plot bookmark: toWrd() replaces the picture
    .evalToWrd(bm$code, bookmark = bm$name, args = bm$args, plot = TRUE,
               wrd = wrd)
    
  } else {
    warning(gettextf("unknown bookmark type %s", bm$type))
  }
  
  invisible()
  
}


# The selected code, parsed once into one braced expression
.parseCode <- function(text) {
  exprs <- parse(text = text, keep.source = FALSE)
  as.call(c(as.name("{"), as.list(exprs)))
}


# "width = 15, res = 150" as a named list of expressions; the text is parsed
# as an argument list, never evaluated here
.parseArgs <- function(text) {
  cl <- parse(text = paste0("f(", text, ")"), keep.source = FALSE)[[1L]]
  args <- as.list(cl)[-1L]
  if (length(args) && (is.null(names(args)) || !all(nzchar(names(args)))))
    stop("bookmark arguments must be named, e.g. (width = 15)", call. = FALSE)
  args
}


# Evaluate the selected code in the global environment - where code run
# from the editor lives - and write its result (or its plot) to Word. The
# call is built from language objects: the selection is not embedded in
# generated source text.
.evalToWrd <- function(code, bookmark, args = list(), plot = FALSE,
                       wrd = NULL, envir = globalenv()) {
  x  <- if (plot) as.call(list(quote(pons::wrdPlot), code)) else code
  cl <- as.call(c(list(quote(pons::toWrd), x), args,
                  list(bookmark = bookmark, wrd = wrd)))
  eval(cl, envir)
}





#' @rdname pons-addins
#' @export
xrecreateBookmark <- function(){
  
  opt <- options(useFancyQuotes = FALSE); on.exit(options(opt))
  
  sel <- rstudioapi::getActiveDocumentContext()$selection[[1]]$text
  
  if(sel != "") {
    
    bm <- .parseBookmark(sel)
    
    # create bookmark at current position if it's not already there
    if(is.null(wrdBookmark(bm$name))){
      # create new bookmark with the name in bm
      if(sel=="\n") sel <- "'\n'"
        pons::wrdAddBookmark(name=bm$name)
      # rstudioapi::sendToConsole(gettextf("pons::wrdAddBookmark(name='%s')", bm$name), 
      #                           focus = FALSE)
    }
    
    .updateBookmark(bm)
    
  } else {
    message("No selection!")
  }
  
}






