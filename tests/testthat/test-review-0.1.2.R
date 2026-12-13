# Regression tests from the code review of pons 0.1.2 (identifiers refer to
# the findings). No Office, no live COM, no user files.
.pfun <- function(name) get(name, envir = asNamespace("pons"), inherits = FALSE)
# Local overrides in a private child environment, never in the live namespace.
.pcopy <- function(name, ...) {
  f <- .pfun(name)
  environment(f) <- list2env(list(...), parent = environment(f))
  f
}
.prange <- function(...) {
  x <- list(...)
  structure(list(values = x, nrow = length(x[[1]]), ncol = length(x)),
            class = "XLRange")
}

test_that("W1 page break works without attached data or global constants", {
  # Shadow a possible search-path binding with a failing active binding
  # only if the namespace itself cannot resolve wdConst internally.
  f <- .pfun("wrdPageBreak")
  if (!exists("wdConst", environment(f), inherits = FALSE)) {
    e <- new.env(parent = environment(f))
    makeActiveBinding("wdConst", function(...) stop("external wdConst lookup"), e)
    environment(f) <- e
  }
  rec <- new.env()
  sel <- list(Collapse = function(Direction) rec$dir <- Direction,
              InsertBreak = function(Type) rec$type <- Type)
  f(wrd = list(Selection = sel))
  expect_equal(rec$type, pons::wdConst$wdPageBreak)
  expect_equal(rec$dir, pons::wdConst$wdCollapseEnd)
})

test_that("W2 delete uses the explicitly supplied session", {
  rec <- new.env()
  bm <- list(Delete = function() rec$deleted <- TRUE)
  w <- list(ActiveDocument = list(Bookmarks = list(
    exists = function(...) TRUE, Exists = function(...) TRUE, Item = function(...) bm)))
  f <- .pcopy("wrdDeleteBookmark", wrdBookmark = function(name, wrd = NULL) {
    if (!identical(wrd, w)) stop("wrong Word instance")
    bm
  })
  expect_true(f("abc", wrd = w))
  expect_true(rec$deleted)
})

test_that("W3 invalid font cannot erase existing content", {
  rec <- new.env()
  rec$lost <- FALSE
  rng <- list(Tables = list(Count = 0L), Start = 1L, End = 5L,
              Delete = function() rec$lost <- TRUE, Select = function() NULL)
  b <- list(Exists = function(...) TRUE, Item = function(...) list(Range = rng))
  w <- list(ActiveDocument = list(Bookmarks = b),
            Selection = list(Collapse = function(...) NULL, Start = 1L))
  expect_error(pons::toWrd("new", font = 42, bookmark = "abc", wrd = w), "font")
  expect_false(rec$lost)
})

test_that("W4 failed rename preserves previous bookmark", {
  rec <- new.env()
  rec$lost <- FALSE
  b <- list(Exists = function(n) n == "old",
            Add = function(...) stop("Add failed"))
  f <- .pcopy("wrdRenameBookmark", wrdBookmark = function(...)
    list(Range = list(), Delete = function() rec$lost <- TRUE))
  expect_error(f("old", "new", list(ActiveDocument = list(Bookmarks = b))), "Add failed")
  expect_false(rec$lost)
})

test_that("W5 automatic names must skip occupied candidates", {
  rec <- new.env()
  rec$n <- 0L
  b <- list(Exists = function(...) {rec$n <- rec$n + 1L; rec$n == 1L},
            Item = function(...) stop("attempt to overwrite"),
            Add = function(...) NULL)
  w <- list(ActiveDocument = list(Bookmarks = b, Range = function(...) NULL),
            Selection = list(Start = 1L, Collapse = function(...) NULL))
  f <- .pcopy(".toWrdBookmark", toWrd = function(...) NULL, wdConst = pons::wdConst)
  expect_match(f(list("x"), TRUE, wrd = w), "^bmt[0-9]{9}$")
})

test_that("M1 GLM subset and prefiltered data give the same pseudo R2", {
  d <- data.frame(y = c(0,0,1,1,0,1,1,0), x = 1:8)
  a <- glm(y ~ x, data = d, subset = 3:8, family = binomial())
  b <- glm(y ~ x, data = d[3:8, ], family = binomial())
  l0 <- as.numeric(logLik(glm(y ~ 1, data = d[3:8, ], family = binomial())))
  r2 <- .pfun(".glmPseudoR2")
  expect_equal(r2(a), r2(b))
  expect_equal(unname(r2(a)[1]), 1 - as.numeric(logLik(a)) / l0)
})

.pmodel <- function(kind) {
  d <- data.frame(y = c(0,1,1,NA,0,1,0,1), x = 1:8)
  if (kind == "glm") glm(y ~ x, d, family = binomial(), na.action = na.exclude)
  else lm(y ~ x, d, na.action = na.exclude)
}
for (kind in c("lm","glm")) local({
  k <- kind
  test_that(paste("M2", k, "uses effective n"), {
    m <- .pmodel(k)
    expect_equal(unname(.pfun(paste0(".", k, "FitBlock"))(m)["n"]), nobs(m))
  })
  test_that(paste("M3", k, "aligns fitted values with model frame"), {
    m <- .pmodel(k)
    f <- .pcopy(paste0("xlView.", k), xlView.list = function(x, ...) x)
    z <- f(m, fitted = TRUE)$Data
    expect_equal(z$x, model.frame(m)$x)
    expect_equal(unname(z$.fitted), unname(m$fitted.values))
  })
})
test_that("M4 F test has a clean label", {
  expect_true("p value" %in% names(.pfun(".lmFitBlock")(.pmodel("lm"))))
})
test_that("X1 worksheet names replace all forbidden characters", {
  clean <- .pfun(".xlSheetName")
  expect_identical(clean("a:b/c?d*e[f]g\\h"), "a_b_c_d_e_f_g_h")
})
test_that("X2 header removal precedes logical column simplification", {
  x <- .prange(list("flag", TRUE, NULL, FALSE))
  expect_identical(pons::xlParseRange(x, header = TRUE)$flag, c(TRUE, NA, FALSE))
})
test_that("X3 text following a date must survive", {
  x <- c("2024-01-01 12:30", "2024-01-02abc")
  expect_identical(.pfun(".xlConvert")(x), x)
})
test_that("X4 disjoint areas preserve literal headers", {
  x <- list(.prange(list("Patient ID", 1)), .prange(list("Patient ID", 2)))
  expect_named(pons::xlParseRange(x, header = TRUE), c("Patient ID", "Patient ID.1"))
})
test_that("X5 numeric data retain full precision under a header", {
  expect_identical(pons::xlParseRange(.prange(list("v", pi)), header = TRUE)$v, pi)
})
test_that("X6 generated code preserves doubles", {
  expect_identical(eval(parse(text = .pfun(".xlDeparse")(pi))), pi)
})
test_that("X7 the documented list example accepts summaryDefault", {
  s <- summary(iris$Sepal.Length)
  z <- .pfun(".asBlockData")(s, name = "summary")$data
  expect_equal(nrow(z), length(s))
  expect_identical(z[[1]], names(s))
})
test_that("X8 one-way tables have one label and one count column", {
  x <- table(iris$Species)
  z <- .pfun(".asBlockData")(x)$data
  expect_equal(ncol(z), 2L)
  expect_identical(as.character(z[[1]]), names(x))
  expect_equal(as.numeric(z[[2]]), as.numeric(x))
})
test_that("W6 symbol substitution preserves multi-digit powers", {
  x <- c("10^20", "x^30")
  expect_identical(.pfun(".wrdSymbols")(x, pons::wrdSymbolMap()), x)
})
test_that("X9 model matrix columns are rectangular before COM transfer", {
  mf <- model.frame(lm(mpg ~ poly(wt, 2), mtcars))
  z <- .pfun(".asExcelDataFrame")(mf)
  expect_equal(ncol(z), 3L)
  expect_true(all(lengths(z) == nrow(z)))
})
test_that("control: ordinary GLM pseudo R2 agrees with direct likelihoods", {
  d <- data.frame(y = c(0,0,1,1,0,1,1,0), x = 1:8)
  a <- glm(y ~ x, data = d, family = binomial())
  b <- glm(y ~ 1, data = d, family = binomial())
  l1 <- as.numeric(logLik(a))
  l0 <- as.numeric(logLik(b))
  cs <- 1 - exp(2 * (l0 - l1) / nobs(a))
  expect_equal(unname(.pfun(".glmPseudoR2")(a)),
               c(1 - l1/l0, cs, cs / (1 - exp(2*l0/nobs(a)))))
})
test_that("control: mixed absolute references round-trip at worksheet edges", {
  x <- c("A1", "$XFD$1048576", "B$12:$Z22", "'O''Brien'!E3", "A:B", "1:2")
  for (rc in c("RC", "ZS", "LC")) {
    y <- pons::a1ToR1C1(x, origin = "D20", rc = rc)
    expect_identical(pons::r1C1ToA1(y, origin = "D20", rc = rc), x)
  }
})

# == second review round =====================================================

test_that("no undo without a change: a failing check leaves the user's undo", {
  rec <- new.env()
  rec$undone <- FALSE
  b <- list(Exists = function(...) stop("COM failure"))
  doc <- list(Bookmarks = b, Undo = function(...) rec$undone <- TRUE)
  w <- list(ActiveDocument = doc,
            Selection = list(Start = 1L, Collapse = function(...) NULL))
  f <- .pcopy(".toWrdBookmark", toWrd = function(...) NULL,
              .wrdUndoStart = function(...) list(EndCustomRecord = function() NULL))
  expect_error(f(list("x"), "abc", wrd = w), "COM failure")
  expect_false(rec$undone)
})

test_that("pseudo R2 of a glm fitted with y = FALSE", {
  m  <- glm(am ~ wt, data = mtcars, family = binomial(), y = FALSE)
  m1 <- glm(am ~ wt, data = mtcars, family = binomial())
  expect_equal(.pfun(".glmPseudoR2")(m), .pfun(".glmPseudoR2")(m1))
})

test_that("pseudo R2 of grouped binomial and weighted models", {
  r2 <- .pfun(".glmPseudoR2")
  ref <- function(m, m0) {
    l1 <- as.numeric(logLik(m)); l0 <- as.numeric(logLik(m0)); n <- nobs(m)
    cs <- 1 - exp(2 * (l0 - l1) / n)
    c(1 - l1 / l0, cs, cs / (1 - exp(2 * l0 / n)))
  }
  d <- data.frame(s = c(2, 5, 7, 4, 9, 3), x = 1:6, w = c(1, 2, 1, 3, 1, 2))
  expect_equal(unname(r2(glm(cbind(s, 10 - s) ~ x, binomial, d))),
               ref(glm(cbind(s, 10 - s) ~ x, binomial, d),
                   glm(cbind(s, 10 - s) ~ 1, binomial, d)))
  expect_equal(unname(r2(glm(s ~ x, poisson, d, weights = w))),
               ref(glm(s ~ x, poisson, d, weights = w),
                   glm(s ~ 1, poisson, d, weights = w)))
})

test_that("an invalid table argument fails before the bookmark is cleared", {
  rec <- new.env()
  rec$lost <- FALSE
  rng <- list(Tables = list(Count = 0L), Start = 1L, End = 5L,
              Delete = function() rec$lost <- TRUE, Select = function() NULL)
  b <- list(Exists = function(...) TRUE, Item = function(...) list(Range = rng))
  w <- list(ActiveDocument = list(Bookmarks = b),
            Selection = list(Collapse = function(...) NULL, Start = 1L))
  expect_error(pons::toWrd(data.frame(a = "a"), align = "bad",
                           bookmark = "abc", wrd = w))
  expect_false(rec$lost)
})

# == third review round ======================================================

test_that("no undo when clearing fails before its first deletion", {
  rec <- new.env()
  rec$undone <- FALSE
  rng <- list(Start = 1L, End = 5L, Select = function() NULL)
  rng <- structure(rng, class = "fakeRange")
  b <- list(Exists = function(...) TRUE, Item = function(...) list(Range = rng))
  doc <- list(Bookmarks = b, Undo = function(...) rec$undone <- TRUE)
  w <- list(ActiveDocument = doc,
            Selection = list(Start = 1L, Collapse = function(...) NULL))
  f <- .pcopy(".toWrdBookmark", toWrd = function(...) NULL,
              .wrdUndoStart = function(...) list(EndCustomRecord = function() NULL),
              .wrdClearRange = function(rng, onChange) stop("Tables not readable"))
  expect_error(f(list("x"), "abc", wrd = w), "Tables not readable")
  expect_false(rec$undone)
})

test_that("undo after a deletion that succeeded", {
  rec <- new.env()
  rec$undone <- FALSE
  b <- list(Exists = function(...) TRUE,
            Item = function(...) list(Range = list(Select = function() NULL)))
  doc <- list(Bookmarks = b, Undo = function(...) rec$undone <- TRUE)
  w <- list(ActiveDocument = doc,
            Selection = list(Start = 1L, Collapse = function(...) NULL))
  f <- .pcopy(".toWrdBookmark", toWrd = function(...) NULL,
              .wrdUndoStart = function(...) list(EndCustomRecord = function() NULL),
              .wrdClearRange = function(rng, onChange) {
                onChange(); stop("second table failed") })
  expect_error(f(list("x"), "abc", wrd = w), "second table failed")
  expect_true(rec$undone)
})

test_that("newpara and bullet are checked before the bookmark is cleared", {
  rec <- new.env()
  rec$lost <- FALSE
  rng <- list(Tables = list(Count = 0L), Start = 1L, End = 5L,
              Delete = function() rec$lost <- TRUE, Select = function() NULL)
  b <- list(Exists = function(...) TRUE, Item = function(...) list(Range = rng))
  w <- list(ActiveDocument = list(Bookmarks = b),
            Selection = list(Collapse = function(...) NULL, Start = 1L))
  expect_error(pons::toWrd("new", newpara = NA, bookmark = "abc", wrd = w),
               "newpara")
  expect_error(pons::toWrd("new", bullet = "yes", bookmark = "abc", wrd = w),
               "bullet")
  expect_false(rec$lost)
})

test_that("no undo when the document length cannot be read", {
  rec <- new.env()
  rec$undone <- FALSE
  b <- list(Exists = function(...) FALSE)
  doc <- list(Bookmarks = b, Range = function(...) NULL,
              Undo = function(...) rec$undone <- TRUE)
  w <- list(ActiveDocument = doc,
            Selection = list(Start = 1L, Collapse = function(...) NULL))
  # the stub passes the dry run and fails only when really writing
  f <- .pcopy(".toWrdBookmark", toWrd = function(..., wrd) {
                if (inherits(wrd, "ponsDryRun")) return(NULL)
                stop("write failed") },
              .wrdUndoStart = function(...) list(EndCustomRecord = function() NULL))
  # the double has no Content: the document length is unreadable
  expect_error(f(list("x"), "abc", wrd = w), "write failed")
  expect_false(rec$undone)
})

test_that("undo when writing changed the document length", {
  rec <- new.env()
  rec$undone <- FALSE
  # an environment as document, so that writing can change its length
  doc <- new.env()
  doc$Bookmarks <- list(Exists = function(...) FALSE)
  doc$Range     <- function(...) NULL
  doc$Undo      <- function(...) rec$undone <- TRUE
  doc$Content   <- list(End = 10L)
  w <- list(ActiveDocument = doc,
            Selection = list(Start = 1L, Collapse = function(...) NULL))
  f <- .pcopy(".toWrdBookmark",
              toWrd = function(..., wrd) {
                if (inherits(wrd, "ponsDryRun")) return(NULL)
                doc$Content <- list(End = 20L); stop("write failed") },
              .wrdUndoStart = function(...) list(EndCustomRecord = function() NULL))
  expect_error(f(list("x"), "abc", wrd = w), "write failed")
  expect_true(rec$undone)
})
