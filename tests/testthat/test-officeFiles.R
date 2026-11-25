# Word and Excel document functions with fake COM objects (helper-fakecom.R):
# the tests check the calls that would reach Office.

# a fake document or workbook recording the calls made on it. A save writes
# "new" to the target file; with fail = TRUE it writes "partial" and then
# fails, as a COM call breaking off would.
fakeDoc <- function(path = "C:\\docs", fullName = "C:\\docs\\a.docx",
                    fail = FALSE) {
  d <- fakeCOM(Path = path, FullName = fullName, calls = list())
  rec <- function(name) function(...) {
    args <- list(...)
    fn <- args$FileName %||% args$Filename %||% args$OutputFileName
    if (!is.null(fn)) {
      # a file to be replaced must be moved aside when Office saves
      args$existed <- file.exists(fn)
      writeLines(if (fail) "partial" else "new", fn)
    }
    d$calls[[length(d$calls) + 1L]] <- c(list(call = name), args)
    if (fail && !is.null(fn)) stop("COM error")
    invisible()
  }
  d$Save                <- rec("Save")
  d$SaveAs              <- rec("SaveAs")
  d$SaveAs2             <- rec("SaveAs2")
  d$ExportAsFixedFormat <- rec("ExportAsFixedFormat")
  d
}


# == Word =======================================================================

test_that("wrdSave saves a document that has a path", {
  doc <- fakeDoc()
  expect_identical(wrdSave(wrd = fakeCOM(ActiveDocument = doc)),
                   "C:\\docs\\a.docx")
  expect_identical(doc$calls[[1L]]$call, "Save")
})

test_that("wrdSave refuses a document never saved", {
  doc <- fakeDoc(path = "")
  expect_error(wrdSave(wrd = fakeCOM(ActiveDocument = doc)), "wrdSaveAs")
  expect_length(doc$calls, 0L)
})

test_that("wrdSaveAs takes the format from the extension", {
  td  <- tmpDir()
  doc <- fakeDoc()
  wrd <- fakeCOM(ActiveDocument = doc)

  wrdSaveAs(file.path(td, "a.docx"), wrd = wrd)
  wrdSaveAs(file.path(td, "a.RTF"), wrd = wrd)
  wrdSaveAs(file.path(td, "a.txt"), format = "docx", wrd = wrd)

  expect_identical(vapply(doc$calls, `[[`, "", "call"), rep("SaveAs2", 3L))
  expect_identical(vapply(doc$calls, function(z) z$FileFormat, 0),
                   c(16, 6, 16))
  expect_identical(basename(doc$calls[[1L]]$FileName), "a.docx")
})

test_that("wrdSaveAs exports PDF instead of saving", {
  td  <- tmpDir()
  doc <- fakeDoc()
  wrdSaveAs(file.path(td, "a.pdf"), wrd = fakeCOM(ActiveDocument = doc))
  expect_identical(doc$calls[[1L]]$call, "ExportAsFixedFormat")
  expect_identical(doc$calls[[1L]]$ExportFormat, 17)
})

test_that("wrdSaveAs: overwrite", {
  td <- tmpDir()
  f  <- file.path(td, "a.docx")
  writeLines("x", f)
  doc <- fakeDoc()
  wrd <- fakeCOM(ActiveDocument = doc)

  expect_error(wrdSaveAs(f, wrd = wrd), "overwrite")
  expect_length(doc$calls, 0L)
  expect_true(file.exists(f))

  wrdSaveAs(f, overwrite = TRUE, wrd = wrd)
  expect_false(doc$calls[[1L]]$existed)   # moved aside while saving
  expect_identical(readLines(f), "new")
  expect_identical(list.files(td, all.files = TRUE, no.. = TRUE), "a.docx")
})

test_that("wrdSaveAs: a failed save restores the replaced file (regression)", {
  td <- tmpDir()
  f  <- file.path(td, "a.docx")
  writeLines("old", f)
  wrd <- fakeCOM(ActiveDocument = fakeDoc(fail = TRUE))

  expect_error(wrdSaveAs(f, overwrite = TRUE, wrd = wrd), "COM error")
  expect_identical(readLines(f), "old")
  expect_identical(list.files(td, all.files = TRUE, no.. = TRUE), "a.docx")
})

test_that(".saveFile: a save that writes nothing keeps the old file", {
  td <- tmpDir()
  f  <- file.path(td, "a.docx")
  writeLines("old", f)
  expect_error(pons:::.saveFile(f, TRUE, function(path) invisible(NULL)),
               "no file was written")
  expect_identical(readLines(f), "old")
  expect_identical(list.files(td, all.files = TRUE, no.. = TRUE), "a.docx")
})

test_that(".saveFile: a directory as target is refused, not moved", {
  td <- tmpDir()
  d  <- file.path(td, "Bericht.pdf")
  dir.create(d)
  called <- FALSE
  expect_error(pons:::.saveFile(d, TRUE, function(path) called <<- TRUE),
               "directory")
  expect_false(called)
  expect_true(dir.exists(d))
})

test_that("wrdSaveAs: a failed save of a new file leaves nothing behind", {
  td  <- tmpDir()
  wrd <- fakeCOM(ActiveDocument = fakeDoc(fail = TRUE))
  expect_error(wrdSaveAs(file.path(td, "a.pdf"), wrd = wrd), "COM error")
  expect_length(list.files(td, all.files = TRUE, no.. = TRUE), 0L)
})

test_that("wrdSaveAs: invalid arguments", {
  td  <- tmpDir()
  wrd <- fakeCOM(ActiveDocument = fakeDoc())
  expect_error(wrdSaveAs(file.path(td, "a.xyz"), wrd = wrd),
               "cannot derive the format")
  expect_error(wrdSaveAs(file.path(td, "a"), wrd = wrd),
               "cannot derive the format")
  expect_error(wrdSaveAs(file.path(td, "a.docx"), format = "xlsx", wrd = wrd),
               "'format' must be one of")
  expect_error(wrdSaveAs(file.path(td, "nodir", "a.docx"), wrd = wrd),
               "directory not found")
  expect_error(wrdSaveAs(file.path(td, "a.docx"), overwrite = NA, wrd = wrd),
               "TRUE or FALSE")
  expect_error(wrdSaveAs(c("a.docx", "b.docx"), wrd = wrd), "single file")
})

test_that("wrdOpen checks the file before starting Word", {
  expect_error(wrdOpen(file.path(tmpDir(), "missing.docx")),
               "file not found")
  expect_error(wrdOpen(1), "single file name")
})

test_that("wrdHeading writes text in a built-in heading style", {
  rec <- new.env()
  local_mocked_bindings(
    toWrd.character = function(x, ..., wrd = NULL) {
      rec$x <- x; rec$args <- list(...); rec$wrd <- wrd
      invisible()
    }
  )
  wrdHeading("Results", level = 2, wrd = "W")
  expect_identical(rec$x, "Results")
  expect_identical(rec$args$style, wdConst$wdStyleHeading2)
  expect_true(rec$args$newpara)
  expect_identical(rec$wrd, "W")
})

test_that("wrdHeading: invalid arguments, before Word is touched", {
  expect_error(wrdHeading(1), "character")
  expect_error(wrdHeading(NA_character_), "character")
  expect_error(wrdHeading("a", level = 0), "1 to 9")
  expect_error(wrdHeading("a", level = 10), "1 to 9")
  expect_error(wrdHeading("a", level = 1.5), "1 to 9")
  expect_error(wrdHeading("a", level = "1"), "1 to 9")
})

test_that("wrdPageBreak collapses the selection, then inserts the break", {
  log <- character(0)
  sel <- fakeCOM(
    Collapse    = function(Direction) log <<- c(log, paste("collapse", Direction)),
    InsertBreak = function(Type) log <<- c(log, paste("break", Type)))
  wrd <- fakeCOM(Selection = sel)

  wrdPageBreak(wrd = wrd)
  wrdPageBreak("section", wrd = wrd)
  expect_identical(log, c(
    paste("collapse", wdConst$wdCollapseEnd),
    paste("break", wdConst$wdPageBreak),
    paste("collapse", wdConst$wdCollapseEnd),
    paste("break", wdConst$wdSectionBreakNextPage)))
  expect_error(wrdPageBreak("line", wrd = wrd))
})


# == Excel ======================================================================

test_that("xlSave saves a workbook that has a path", {
  wb <- fakeDoc(fullName = "C:\\docs\\a.xlsx")
  expect_identical(xlSave(xl = fakeCOM(ActiveWorkbook = wb)),
                   "C:\\docs\\a.xlsx")
  expect_identical(wb$calls[[1L]]$call, "Save")
  expect_error(xlSave(xl = fakeCOM(ActiveWorkbook = fakeDoc(path = ""))),
               "xlSaveAs")
})

test_that("xlSaveAs takes the format from the extension", {
  td <- tmpDir()
  wb <- fakeDoc()
  xl <- fakeCOM(ActiveWorkbook = wb)

  for (ext in c("xlsx", "xlsm", "xlsb", "xls", "csv"))
    xlSaveAs(file.path(td, paste0("a.", ext)), xl = xl)

  expect_identical(vapply(wb$calls, `[[`, "", "call"), rep("SaveAs", 5L))
  expect_identical(vapply(wb$calls, function(z) z$FileFormat, 0),
                   c(51, 52, 50, 56, 6))
})

test_that("xlSaveAs exports PDF instead of saving", {
  wb <- fakeDoc()
  xlSaveAs(file.path(tmpDir(), "a.pdf"),
           xl = fakeCOM(ActiveWorkbook = wb))
  expect_identical(wb$calls[[1L]]$call, "ExportAsFixedFormat")
  expect_identical(wb$calls[[1L]]$Type, 0)
})

test_that("xlSaveAs: overwrite and invalid format", {
  td <- tmpDir()
  f  <- file.path(td, "a.xlsx")
  writeLines("x", f)
  wb <- fakeDoc()
  xl <- fakeCOM(ActiveWorkbook = wb)
  expect_error(xlSaveAs(f, xl = xl), "overwrite")
  xlSaveAs(f, overwrite = TRUE, xl = xl)
  expect_false(wb$calls[[1L]]$existed)
  expect_identical(readLines(f), "new")

  writeLines("old", f)
  xlf <- fakeCOM(ActiveWorkbook = fakeDoc(fail = TRUE))
  expect_error(xlSaveAs(f, overwrite = TRUE, xl = xlf), "COM error")
  expect_identical(readLines(f), "old")
  expect_identical(list.files(td, all.files = TRUE, no.. = TRUE), "a.xlsx")
  expect_error(xlSaveAs(file.path(td, "a.docx"), xl = xl),
               "cannot derive the format")
})

test_that("xlOpen checks the file before starting Excel", {
  expect_error(xlOpen(file.path(tmpDir(), "missing.xlsx")),
               "file not found")
})

test_that("xlNamedRanges lists names, hidden ones on request", {
  item <- function(name, ref, visible)
    fakeCOM(Name = name, RefersTo = ref, Visible = visible)
  items <- list(item("rate", "=Sheet1!$B$1", TRUE),
                item("_FilterDatabase", "=Sheet1!$A$1:$C$9", FALSE),
                item("Sheet2!data", "=Sheet2!$A$1:$D$20", TRUE))
  nms <- fakeCOM(Count = 3L, Item = function(i) items[[i]])
  xl  <- fakeCOM(ActiveWorkbook = fakeCOM(Names = nms))

  r <- xlNamedRanges(xl = xl)
  expect_identical(r$name, c("rate", "Sheet2!data"))
  expect_identical(r$refersTo, c("=Sheet1!$B$1", "=Sheet2!$A$1:$D$20"))
  expect_identical(rownames(r), c("1", "2"))

  expect_identical(nrow(xlNamedRanges(hidden = TRUE, xl = xl)), 3L)
  expect_error(xlNamedRanges(hidden = NA, xl = xl), "TRUE or FALSE")
})

test_that("xlNamedRanges: a workbook without names", {
  nms <- fakeCOM(Count = 0L, Item = function(i) stop("no item"))
  r <- xlNamedRanges(xl = fakeCOM(ActiveWorkbook = fakeCOM(Names = nms)))
  expect_identical(nrow(r), 0L)
  expect_named(r, c("name", "refersTo", "visible"))
})


# == sessions ===================================================================

test_that("closeXl quits Excel without arguments (regression)", {
  log <- character(0)
  xl <- fakeCOM(Name = "Microsoft Excel", DisplayAlerts = TRUE,
                Quit = function() log <<- c(log, "quit"))
  env <- get(".xl_env", envir = asNamespace("pons"))

  env$default <- xl
  closeXl()
  expect_identical(log, "quit")
  expect_false(xl$DisplayAlerts)          # discard, don't ask
  expect_null(env$default)

  # the instance may come with alerts switched off: Excel must still ask
  xl$DisplayAlerts <- FALSE
  env$default <- xl
  closeXl(save = TRUE)
  expect_identical(log, c("quit", "quit"))
  expect_true(xl$DisplayAlerts)

  expect_error(closeXl(save = NA), "TRUE or FALSE")
  expect_error(closeXl(save = c(TRUE, FALSE)), "TRUE or FALSE")
})

test_that("closeXl: a failing Quit() leaves Excel as it was", {
  xl <- fakeCOM(Name = "Microsoft Excel", DisplayAlerts = TRUE,
                Quit = function() stop("Quit failed"))
  env <- get(".xl_env", envir = asNamespace("pons"))
  old <- env$default
  on.exit(env$default <- old, add = TRUE)

  env$default <- xl
  expect_error(closeXl(), "Quit failed")
  expect_true(xl$DisplayAlerts)           # restored
  expect_identical(env$default, xl)       # session kept
})
