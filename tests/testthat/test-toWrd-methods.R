# The table methods only prepare a data.frame for toWrd.data.frame(), which
# is mocked here: the tests check what would be sent to Word.

capture_df <- function(env = parent.frame()) {
  rec <- new.env()
  local_mocked_bindings(
    .resolveWrd      = function(wrd) "WRD",
    toWrd.data.frame = function(x, ..., wrd = NULL) {
      rec$x <- x; rec$args <- list(...); rec$wrd <- wrd
      invisible(fakeTable(nrow(x) + 1L))
    },
    toWrd.character  = function(x, ..., wrd = NULL) {
      rec$text <- x; rec$targs <- list(...)
      invisible()
    },
    .env = env
  )
  rec
}


# == toWrd.data.frame: text sent to Word ====================================

test_that("toWrd.data.frame inserts header + rows and converts to a table", {
  rec <- new.env()
  local_mocked_bindings(
    .resolveWrd     = function(wrd) "WRD",
    .wrdInsertRange = function(txt, wrd) {
      rec$txt <- txt
      fakeCOM(ConvertToTable = function(...) {
        rec$conv <- list(...)
        stop("stop after conversion")
      })
    }
  )
  d <- data.frame(a = c("x", "y"), b = c("-1.5", NA))
  expect_error(toWrd(d), "stop after conversion")
  expect_identical(rec$txt, "a\tb\rx\t\u{2212}1.5\ry\t")
  expect_identical(rec$conv, list(Separator = 1L, NumRows = 3L, NumColumns = 2L))
})

test_that("toWrd.data.frame rejects invalid alignments before touching Word", {
  local_mocked_bindings(
    .resolveWrd     = function(wrd) "WRD",
    .wrdInsertRange = function(txt, wrd) stop("Word touched")
  )
  d <- data.frame(a = 1, b = 2)
  expect_error(toWrd(d, align = c("l", "x")), "align")
  expect_error(toWrd(d, halign = "d"), "halign")
})


# == matrix ===================================================================

test_that("a matrix with dimnames gets a row name column", {
  rec <- capture_df()
  m <- matrix(c(1.5, 2, 3.25, NA), 2,
              dimnames = list(grp = c("a", "b"), c("x", "y")))
  toWrd(m, wrd = "W")

  expect_identical(names(rec$x), c("grp", "x", "y"))
  expect_identical(rec$x$grp, c("a", "b"))
  expect_identical(trimws(rec$x$x), c("1.50", "2.00"))           # common decimals
  expect_identical(rec$x$y[2], NA_character_)            # NA kept for na=
  expect_identical(rec$args$align, c("l", "d", "d"))
  expect_identical(rec$wrd, "W")
})

test_that("matrix options: rownames, rowtitle, digits, align, font", {
  rec <- capture_df()
  m <- matrix(c(pi, exp(1)), 1, dimnames = list("r1", c("p", "e")))

  toWrd(m, rownames = FALSE)
  expect_identical(names(rec$x), c("p", "e"))
  expect_identical(rec$args$align, c("d", "d"))

  toWrd(m, rowtitle = "Row", digits = 2)
  expect_identical(names(rec$x)[1], "Row")
  expect_identical(rec$x$p, "3.14")              # 2 decimals

  toWrd(m, align = "r", font = list(name = "Arial", size = 8))
  expect_identical(rec$args$align, "r")
  expect_identical(rec$args$font, list(name = "Arial", size = 8))
})

test_that("matrix and table row names can be relabelled", {
  rec <- capture_df()
  m <- matrix(1:2, 2, dimnames = list(c("a", "b"), "v"))
  toWrd(m, labels = c(b = "Beta"))
  expect_identical(rec$x[[1]], c("a", "Beta"))

  toWrd(table(sex = c("f", "m", "m")), labels = c(f = "female", m = "male"))
  expect_identical(rec$x$sex, c("female", "male"))
})

test_that("a matrix without dimnames gets empty headers and no row column", {
  rec <- capture_df()
  toWrd(matrix(1:4, 2))
  expect_identical(names(rec$x), c("", ""))
  expect_identical(rec$x[[1]], c("1", "2"))

  toWrd(matrix(1:4, 2), rownames = TRUE)                 # forced, but none
  expect_identical(rec$x[[1]], c("", ""))
})

test_that("a character matrix is passed unchanged, duplicated names kept", {
  rec <- capture_df()
  m <- matrix(c(" a", "b", "c", "d"), 2, dimnames = list(NULL, c("v", "v")))
  toWrd(m)
  expect_identical(names(rec$x), c("v", "v"))
  expect_identical(rec$x[[1]], c(" a", "b"))
})


# == table ====================================================================

test_that("a 1-dimensional table becomes a frequency column", {
  rec <- capture_df()
  toWrd(table(cyl = c(4, 4, 6, 8, 8, 8)))
  expect_identical(names(rec$x), c("cyl", "Freq"))
  expect_identical(trimws(rec$x$cyl), c("4", "6", "8"))
  expect_identical(trimws(rec$x$Freq), c("2", "1", "3"))

  toWrd(table(c("a", "b")), freqtitle = "n")
  expect_identical(names(rec$x), c("", "n"))
})

test_that("a 2-dimensional table is written like a matrix", {
  rec <- capture_df()
  tab <- table(g = c("a", "a", "b"), h = c("x", "y", "y"))
  toWrd(tab)
  expect_identical(names(rec$x), c("g", "x", "y"))
  expect_identical(trimws(rec$x$x), c("1", "0"))

  toWrd(prop.table(tab, 1), digits = 2)
  expect_identical(trimws(rec$x$y), c("0.50", "1.00"))
})

test_that("higher dimensional tables are flattened, font is passed on", {
  rec <- capture_df()
  tab <- table(a = c(1, 1, 2), b = c("u", "v", "v"), c = c("p", "p", "q"))
  toWrd(tab, font = list(name = "Arial", size = 9))
  expect_identical(nrow(rec$x), 4L)                      # a x b combinations
  expect_identical(ncol(rec$x), 3L)                      # row names + c levels
  expect_identical(rec$args$font, list(name = "Arial", size = 9))
})


# == TOne =====================================================================

tone <- function(legend = TRUE) {
  m <- rbind(c("n",     "8",         "4 (50.0%)",  "4 (50.0%)",  ""),
             c("num",   "4.5 (2.4)", "2.5 (1.3)",  "6.5 (1.3)",  "0.021 *'"),
             c("cat",   "",          "",           "",           "0.80 \""),
             c("  a",   "3 (37.5%)", "2 (50.0%)",  "1 (25.0%)",  ""),
             c("  b",   "5 (62.5%)", "2 (50.0%)",  "3 (75.0%)",  ""))
  colnames(m) <- c("var", "total", "x", "y", "")
  if (!legend) m <- m[, -5]
  structure(m, legend = if (legend) "') Kruskal-Wallis test\nSignif. codes: 0 '***'",
            class = "TOne")
}

test_that("TOne: empty first header, indented levels, decimal p-values", {
  rec <- capture_df()
  toWrd(tone())

  expect_identical(names(rec$x), c("", "total", "x", "y", ""))
  expect_identical(rec$x[[1]][4], "\u{00A0}\u{00A0}\u{00A0}a")
  expect_identical(rec$x[[1]][2], "num")                 # not indented
  expect_identical(rec$args$align, c("l", "r", "r", "r", "d"))
})

test_that("TOne: legend below the table in a smaller font, optional", {
  rec <- capture_df()
  toWrd(tone(), font = list(name = "Arial Narrow", size = 10))
  expect_identical(rec$text,
                   c("') Kruskal-Wallis test", "Signif. codes: 0 '***'", ""))
  expect_identical(rec$targs$font, list(name = "Arial Narrow", size = 8))

  rec$text <- NULL
  toWrd(tone(), legend = FALSE)
  expect_null(rec$text)
})

test_that("TOne without tests: no decimal column, no legend", {
  rec <- capture_df()
  toWrd(tone(legend = FALSE))
  expect_identical(rec$args$align, c("l", "r", "r", "r"))
  expect_null(rec$text)
})

test_that("TOne: user indent and align win", {
  rec <- capture_df()
  toWrd(tone(), indent = "--", align = "c")
  expect_identical(rec$x[[1]][5], "--b")
  expect_identical(rec$args$align, "c")
})


# == TMod =====================================================================

# a stand-in for alloy's format.TMod(): the class FakeTMod only exists here
registerS3method("format", "FakeTMod", function(x, ...) {
  x$args <- list(...)
  assign("fmtArgs", list(...), envir = x$rec)
  list(coef  = data.frame(coef = c("(Intercept)", "age"),
                          m1 = c("-5.248 ***", "0.430 ***")),
       stats = if (x$stats)
                 data.frame(coef = c("AIC", "N"), m1 = c("4192.761", "10333"))
               else
                 data.frame(coef = character(0), m1 = character(0)))
}, envir = asNamespace("pons"))

tmod <- function(rec, stats = TRUE)
  structure(list(rec = rec, stats = stats), class = c("FakeTMod", "TMod"))

test_that("TMod: coefficients and statistics in one table, rule between", {
  rec <- capture_df()
  tab <- toWrd(tmod(rec))

  expect_identical(names(rec$x), c("", "m1"))
  expect_identical(rec$x[[1]], c("(Intercept)", "age", "AIC", "N"))
  # header + 2 coefficients -> the rule is the top border of row 4
  expect_named(tab$rows[[4]]$borders, "-1")
  expect_length(unlist(lapply(tab$rows[-4], `[[`, "borders")), 0L)
})

test_that("TMod: format arguments and rowtitle are passed on", {
  rec <- capture_df()
  toWrd(tmod(rec), digits = 2, naForm = "", output = "extended",
        rowtitle = "Coefficients")
  expect_identical(rec$fmtArgs,
                   list(digits = 2, naForm = "", output = "extended"))
  expect_identical(names(rec$x)[1], "Coefficients")
})

test_that("TMod: labels apply to coefficients and statistics", {
  rec <- capture_df()
  toWrd(tmod(rec), labels = c(age = "Age (years)", N = "n", foo = "bar"))
  expect_identical(rec$x[[1]], c("(Intercept)", "Age (years)", "AIC", "n"))

  toWrd(tmod(rec), labels = function(x) sub("[()]", "", x))
  expect_identical(rec$x[[1]][1], "Intercept)")
})

test_that("TMod: a missing format.TMod() gives a clear error", {
  capture_df()
  x <- structure(list(1, 2), class = c("NoFmtTMod", "TMod"))
  expect_error(toWrd(x), "format.TMod")
})

test_that("TMod without statistics has no rule", {
  rec <- capture_df()
  tab <- toWrd(tmod(rec, stats = FALSE))
  expect_identical(nrow(rec$x), 2L)
  expect_length(unlist(lapply(tab$rows, `[[`, "borders")), 0L)
})


# == default ==================================================================

test_that("toWrd.default writes the printed output as text", {
  rec <- capture_df()
  toWrd(1:3)
  expect_match(paste(rec$text, collapse = "\n"), "[1] 1 2 3", fixed = TRUE)
})


# == bookmarks ================================================================

# a fake document: bookmarks and ranges are recorded, the cursor moves by
# the number of characters "written"
fakeDoc <- function(existing = character()) {
  st <- fakeCOM(pos = 10, added = list(), deleted = 0L, selected = NULL)
  rangeOf <- function(s, e) fakeCOM(Start = s, End = e)
  bm <- function(name) {
    r <- fakeCOM(Start = 20, End = 30)
    r$Tables <- fakeCOM(Count = 2L, Item = function(i)
      fakeCOM(Delete = function() st$deleted <- st$deleted + 1L))
    r$Delete <- function() st$deleted <- st$deleted + 10L
    r$Select <- function() st$selected <- name
    fakeCOM(Range = r)
  }
  bms <- fakeCOM(
    Exists = function(n) n %in% existing,
    Item   = bm,
    Add    = function(n, r) st$added[[n]] <- c(r$Start, r$End))
  doc <- fakeCOM(Bookmarks = bms, Range = rangeOf)
  sel <- fakeCOM(Collapse = function(...) NULL)
  makeActiveBinding("Start", function() st$pos, sel)
  wrd <- fakeCOM(ActiveDocument = doc, Selection = sel)
  list(wrd = wrd, st = st)
}

test_that("bookmark encloses the output of any method", {
  fd <- fakeDoc()
  local_mocked_bindings(
    .resolveWrd     = function(wrd) fd$wrd,
    toWrd.character = function(x, ..., wrd = NULL) {
      # the dry run before writing (it stops at .resolveWrd(), which is
      # mocked here) must not count as output
      if (inherits(wrd, "ponsDryRun")) return(NULL)
      fd$st$pos <- fd$st$pos + sum(nchar(x)); "written"
    })
  res <- toWrd("abcde", bookmark = "bmtTest")
  expect_identical(as.vector(res), "bmtTest")
  expect_identical(attr(res, "result"), "written")
  expect_identical(fd$st$added, list(bmtTest = c(10, 15)))
  expect_identical(fd$st$deleted, 0L)
})

test_that("an existing bookmark is cleared (tables first) and rewritten", {
  fd <- fakeDoc(existing = "bmtOld")
  local_mocked_bindings(
    .resolveWrd     = function(wrd) fd$wrd,
    toWrd.character = function(x, ..., wrd = NULL) NULL)
  toWrd("x", bookmark = "bmtOld")
  expect_identical(fd$st$deleted, 12L)                  # 2 tables + text
  expect_identical(fd$st$selected, "bmtOld")
  expect_named(fd$st$added, "bmtOld")
})

test_that("bookmark is removed from the method arguments, font kept if given", {
  fd <- fakeDoc()
  rec <- new.env()
  local_mocked_bindings(
    .resolveWrd      = function(wrd) fd$wrd,
    toWrd.data.frame = function(x, ..., wrd = NULL) { rec$args <- list(...); NULL })
  toWrd(data.frame(a = 1), bookmark = "b1", na = "-")
  expect_identical(rec$args, list(na = "-"))           # method default font
  toWrd(data.frame(a = 1), font = list(size = 8), bookmark = "b1")
  expect_identical(rec$args, list(font = list(size = 8)))
})

test_that("bookmark names: TRUE generates one, invalid names are rejected", {
  nm <- pons:::.wrdBookmarkName
  expect_match(nm(TRUE), "^bmt[0-9]{9}$")
  expect_identical(nm("Coefs_2"), "Coefs_2")
  expect_identical(nm(strrep("a", 40)), strrep("a", 40))
  expect_error(nm(strrep("a", 41)), "bookmark")
  expect_error(nm("_hidden"), "bookmark")
  expect_error(nm("1st"), "bookmark")
  expect_error(nm("a b"), "bookmark")
  expect_error(nm(c("a", "b")), "bookmark")
  expect_error(nm(FALSE), "bookmark")
})


# == fonts and printed summaries ==============================================

test_that("font = 'fix', NULL and lists are resolved, others rejected", {
  fs <- pons:::.wrdFontSpec
  expect_identical(unclass(fs("fix")), list(name = "Consolas", size = 10))
  expect_null(fs(NULL))
  expect_identical(fs(NULL, default = list(size = 9)), list(size = 9))
  expect_identical(fs(list(name = "Arial")), list(name = "Arial"))
  expect_error(fs("Arial"), "font must be")
  expect_error(fs(10), "font must be")
})

test_that("tables accept font = 'fix' and check it before writing", {
  rec <- new.env()
  local_mocked_bindings(
    .resolveWrd     = function(wrd) "WRD",
    .wrdInsertRange = function(txt, wrd) {
      rec$txt <- txt
      fakeCOM(ConvertToTable = function(...) stop("converted"))
    })
  expect_error(toWrd(data.frame(a = 1), font = "fix"), "converted")
  rec$txt <- NULL
  expect_error(toWrd(data.frame(a = 1), font = "Arial"), "font must be")
  expect_null(rec$txt)                                 # nothing written
})

test_that("summary() of a vector is written as printed text", {
  rec <- capture_df()
  toWrd(summary(c(1, 2, 3, 10)), font = "fix")
  expect_null(rec$x)                                   # no table
  expect_match(paste(rec$text, collapse = "\n"), "Min.", fixed = TRUE)
  expect_identical(rec$targs$font, "fix")
})


# == number formats via fm() ==================================================

test_that("matrix and table numbers are formatted by fm(): digits, fmt", {
  rec <- capture_df()
  tab <- table(g = c("a", "a", "b"), h = c("x", "y", "y"))
  toWrd(prop.table(tab, 1), fmt = "%", digits = 1)
  # fm() pads a matrix to a common width, toWrd.data.frame() trims
  expect_identical(trimws(rec$x$x), c("50.0%", "0.0%"))
  expect_identical(trimws(rec$x$y), c("50.0%", "100.0%"))
})

test_that("numeric data.frame columns are formatted by fm()", {
  cl <- pons:::.wrdTabCells(data.frame(a = c("u", "v"), b = c(1.5, 2),
                                       c = c(0.123, NA)))
  expect_identical(unname(cl$body[, "b"]), c("1.5", "2.0"))
  expect_identical(unname(cl$body[, "c"]), c("0.123", ""))

  cl <- pons:::.wrdTabCells(data.frame(b = c(1.4, 2), c = c(0.123, 1)),
                            digits = c(0, 2))
  expect_identical(unname(cl$body[, "b"]), c("1", "2"))
  expect_identical(unname(cl$body[, "c"]), c("0.12", "1.00"))

  cl <- pons:::.wrdTabCells(data.frame(p = c(0.5, 0.25)), fmt = "%",
                            digits = 0)
  expect_identical(unname(cl$body[, "p"]), c("50%", "25%"))
})


# == paragraph marks after text ===============================================

test_that("text ends with a paragraph mark only on request", {
  rec <- new.env()
  local_mocked_bindings(
    .resolveWrd     = function(wrd) fakeCOM(Selection = fakeCOM(
                        Collapse = function(...) NULL)),
    .wrdInsertAfter = function(x, wrd) rec$txt <- x)
  toWrd(c("a", "b"))
  expect_identical(rec$txt, "a\nb")
  toWrd(c("a", "b"), newpara = TRUE)
  expect_identical(rec$txt, "a\nb\n")
  toWrd(summary(c(1, 2)))                               # printed output
  expect_match(rec$txt, "\n$")
  toWrd(summary(c(1, 2)), newpara = FALSE)
  expect_false(grepl("\n$", rec$txt))
})


# == fixed format: paragraph style "R Output" =================================

fakeStyles <- function(existing = character()) {
  st <- fakeCOM(added = NULL)
  styles <- fakeCOM(
    Item = function(n) if (n %in% existing) fakeCOM() else stop("no style"),
    Add  = function(Name, Type) {
      s <- fakeCOM(Name = Name, Type = Type, Font = fakeCOM(),
                   ParagraphFormat = fakeCOM())
      st$added <- s
      s
    })
  list(wrd = fakeCOM(ActiveDocument = fakeCOM(Styles = styles)), st = st)
}

test_that("the fix spec has defaults, options override partially", {
  op <- options(pons.fixstyle = NULL); on.exit(options(op), add = TRUE, after = FALSE)
  spec <- pons:::.fixStyleSpec()
  expect_identical(spec, list(name = "R Output", font = "Consolas", size = 10,
                              line = 1.25, before = 0, after = 0))
  op <- options(pons.fixstyle = list(font = "Inconsolata", size = 9)); on.exit(options(op), add = TRUE, after = FALSE)
  spec <- pons:::.fixStyleSpec()
  expect_identical(spec$font, "Inconsolata")
  expect_identical(spec$size, 9)
  expect_identical(spec$name, "R Output")
  expect_identical(unclass(pons:::.wrdFontSpec("fix")),
                   list(name = "Inconsolata", size = 9))
})

test_that("a missing style is created from the spec", {
  op <- options(pons.fixstyle = NULL); on.exit(options(op), add = TRUE, after = FALSE)
  fs <- fakeStyles()
  expect_identical(pons:::.wrdFixStyle(fs$wrd), "R Output")
  s <- fs$st$added
  expect_identical(s$Name, "R Output")
  expect_equal(s$Type, 1)                         # wdConst holds doubles
  expect_equal(s$BaseStyle, -1)
  expect_true(s$NoProofing)
  expect_identical(s$Font$Name, "Consolas")
  expect_identical(s$Font$Size, 10)
  expect_identical(s$ParagraphFormat$LineSpacing, 15)
  expect_identical(s$ParagraphFormat$SpaceBefore, 0)
  expect_identical(s$ParagraphFormat$SpaceAfter, 0)
})

test_that("an existing style is used unchanged", {
  op <- options(pons.fixstyle = list(name = "Code")); on.exit(options(op), add = TRUE, after = FALSE)
  fs <- fakeStyles(existing = "Code")
  expect_identical(pons:::.wrdFixStyle(fs$wrd), "Code")
  expect_null(fs$st$added)
})

test_that("text with font = 'fix' gets the style, not a direct font", {
  op <- options(pons.fixstyle = NULL); on.exit(options(op), add = TRUE, after = FALSE)
  fs <- fakeStyles(existing = "R Output")
  rec <- new.env()
  wrd <- fs$wrd
  wrd$Selection <- fakeCOM(Collapse = function(...) NULL)
  local_mocked_bindings(
    .resolveWrd     = function(wrd) wrd,
    .wrdInsertAfter = function(x, wrd) NULL,
    `wrdStyle<-`    = function(wrd, value) { rec$style <- value; wrd },
    `wrdFont<-`     = function(wrd, value) { rec$font <- value; wrd })
  toWrd("x", font = "fix", wrd = wrd)
  expect_identical(rec$style, "R Output")
  expect_null(rec$font)

  rec$style <- NULL
  toWrd("x", font = "fix", style = "Quote", wrd = wrd)   # explicit style wins
  expect_identical(rec$style, "Quote")
})
