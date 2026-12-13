# Tests for a1ToR1C1()

# -- absolute references ------------------------------------------------------

test_that("a1ToR1C1: absolute cells give row and column numbers", {
  expect_identical(a1ToR1C1("$A$1"), "R1C1")
  expect_identical(a1ToR1C1("$B$5"), "R5C2")
  expect_identical(a1ToR1C1("$b$5"), "R5C2")
})

test_that("a1ToR1C1: column letters are converted base 26", {
  cols <- c("Z", "AA", "AZ", "BA", "ZZ", "AAA", "XFD")
  expect_identical(a1ToR1C1(paste0("$", cols, "$1")),
                   paste0("R1C", c(26, 27, 52, 53, 702, 703, 16384)))
})

test_that("a1ToR1C1: worksheet limits are accepted", {
  expect_identical(a1ToR1C1("$XFD$1048576"), "R1048576C16384")
})

test_that("a1ToR1C1: numbers never in scientific notation (regression)", {
  check <- function() {
    expect_identical(a1ToR1C1("$A$100000"), "R100000C1")
    expect_identical(a1ToR1C1("A100001"), "R[100000]C")
    expect_identical(a1ToR1C1("A1", origin = "A100001"), "R[-100000]C")
  }
  check()
  op <- options(scipen = -9)   # R >= 4.5 warns below -9
  on.exit(options(op), add = TRUE)
  check()
})

test_that("a1ToR1C1: lower-case column letters, incl. i", {
  expect_identical(a1ToR1C1("$i$1"), "R1C9")
  expect_identical(a1ToR1C1("$xfd$1"), "R1C16384")
})


# -- relative and mixed references -------------------------------------------

test_that("a1ToR1C1: relative references are offsets from A1 by default", {
  expect_identical(a1ToR1C1("A1"), "RC")
  expect_identical(a1ToR1C1("B5"), "R[4]C[1]")
})

test_that("a1ToR1C1: mixed references", {
  expect_identical(a1ToR1C1("A$1"), "R1C")
  expect_identical(a1ToR1C1("$A1"), "RC1")
  expect_identical(a1ToR1C1("B$5"), "R5C[1]")
  expect_identical(a1ToR1C1("$B5"), "R[4]C2")
})

test_that("a1ToR1C1: origin shifts relative but not absolute references", {
  expect_identical(a1ToR1C1("A1", origin = "C3"), "R[-2]C[-2]")
  expect_identical(a1ToR1C1("E10", origin = "C3"), "R[7]C[2]")
  expect_identical(a1ToR1C1("$A$1", origin = "C3"), "R1C1")
  expect_identical(a1ToR1C1("A$1", origin = "C3"), "R1C[-2]")
})

test_that("a1ToR1C1: a cell relative to itself is RC", {
  cells <- c("A1", "C3", "AB20", "XFD1048576")
  expect_identical(vapply(cells, function(z) a1ToR1C1(z, origin = z), "",
                          USE.NAMES = FALSE),
                   rep("RC", 4L))
})

test_that("a1ToR1C1: dollar signs in origin are ignored", {
  expect_identical(a1ToR1C1("A1", origin = "$C$3"),
                   a1ToR1C1("A1", origin = "C3"))
})


# -- ranges, rows and columns -------------------------------------------------

test_that("a1ToR1C1: cell ranges", {
  expect_identical(a1ToR1C1("$C$5:$AB$20"), "R5C3:R20C28")
  expect_identical(a1ToR1C1("C5:AB20"), "R[4]C[2]:R[19]C[27]")
})

test_that("a1ToR1C1: entire columns", {
  expect_identical(a1ToR1C1("$A:$C"), "C1:C3")
  expect_identical(a1ToR1C1("$A:$A"), "C1:C1")
  expect_identical(a1ToR1C1("A:C"), "C:C[2]")
})

test_that("a1ToR1C1: entire rows", {
  expect_identical(a1ToR1C1("$1:$10"), "R1:R10")
  expect_identical(a1ToR1C1("1:10"), "R:R[9]")
})


# -- worksheet names ----------------------------------------------------------

test_that("a1ToR1C1: sheet prefix is kept unchanged", {
  expect_identical(a1ToR1C1("Sheet1!$A$1"), "Sheet1!R1C1")
  expect_identical(a1ToR1C1("'Data 2025'!$A$1:$X$500"),
                   "'Data 2025'!R1C1:R500C24")
})

test_that("a1ToR1C1: quoted sheet names may contain '!' and quotes", {
  expect_identical(a1ToR1C1("'a!b'!$A$1"), "'a!b'!R1C1")
  expect_identical(a1ToR1C1("'O''Neil'!$A$1"), "'O''Neil'!R1C1")
})

test_that("a1ToR1C1: 3-D and workbook prefixes are kept", {
  expect_identical(a1ToR1C1("Sheet1:Sheet3!$A$1"), "Sheet1:Sheet3!R1C1")
  expect_identical(a1ToR1C1("[Book1.xlsx]Sheet1!$A$1"),
                   "[Book1.xlsx]Sheet1!R1C1")
})

test_that("a1ToR1C1: a second sheet qualifier is an error (regression)", {
  # was silently half-converted to "Sheet1!A1:Sheet1!R[1]C[1]"
  expect_error(a1ToR1C1("Sheet1!A1:Sheet1!B2"), "one sheet prefix")
})


# -- rc identifiers -----------------------------------------------------------

test_that("a1ToR1C1: rc sets the row and column identifiers", {
  expect_identical(a1ToR1C1("$B$5", rc = "ZS"), "Z5S2")
  expect_identical(a1ToR1C1("$B$5", rc = "LC"), "L5C2")
  expect_identical(a1ToR1C1("B5", rc = "ZS"), "Z[4]S[1]")
  expect_identical(a1ToR1C1("A1", rc = "ZS"), "ZS")
})


# -- vector input -------------------------------------------------------------

test_that("a1ToR1C1: vectorised, NA and empty strings kept", {
  r <- a1ToR1C1(c("A1", "$B$5", NA, "", "C3:F20"))
  expect_identical(r, c("RC", "R5C2", NA, "", "R[2]C[2]:R[19]C[5]"))
  expect_null(names(r))
})

test_that("a1ToR1C1: zero-length input and whitespace", {
  expect_identical(a1ToR1C1(character(0)), character(0))
  expect_identical(a1ToR1C1("  $A$1 "), "R1C1")
})


# -- invalid references -------------------------------------------------------

test_that("a1ToR1C1: malformed ranges are errors", {
  expect_error(a1ToR1C1("A1:"), "Invalid Excel range")
  expect_error(a1ToR1C1(":A1"), "Invalid Excel range")
  expect_error(a1ToR1C1("A1:B2:C3"), "Invalid Excel range")
})

test_that("a1ToR1C1: malformed references are errors", {
  expect_error(a1ToR1C1("1A"), "Invalid Excel reference")
  expect_error(a1ToR1C1("ZZZZ1"), "Invalid Excel reference")
  expect_error(a1ToR1C1("A12345678"), "Invalid Excel reference")
  expect_error(a1ToR1C1("A1$"), "Invalid Excel reference")
})

test_that("a1ToR1C1: whole rows and columns need range form", {
  expect_error(a1ToR1C1("A"), "must be given as a range")
  expect_error(a1ToR1C1("$5"), "must be given as a range")
})

test_that("a1ToR1C1: both ends of a range must be of the same kind", {
  expect_error(a1ToR1C1("A1:C"), "same kind")
  expect_error(a1ToR1C1("1:A"), "same kind")
})

test_that("a1ToR1C1: worksheet limits are enforced", {
  expect_error(a1ToR1C1("XFE1"), "Column outside")
  expect_error(a1ToR1C1("$A$0"), "Row outside")
  expect_error(a1ToR1C1("A1048577"), "Row outside")
  expect_error(a1ToR1C1("A:XFE"), "Column outside")
})

test_that("a1ToR1C1: one invalid element fails the whole call", {
  expect_error(a1ToR1C1(c("A1", "foo")), "foo")
})


# -- argument validation ------------------------------------------------------

test_that("a1ToR1C1: invalid arguments are errors", {
  expect_error(a1ToR1C1(1), "character vector")
  expect_error(a1ToR1C1(factor("A1")), "character vector")
  expect_error(a1ToR1C1("A1", rc = "R"), "two different letters")
  expect_error(a1ToR1C1("A1", rc = NA_character_), "two different letters")
  expect_error(a1ToR1C1("A1", rc = c("RC", "ZS")), "two different letters")
  expect_error(a1ToR1C1("A1", rc = "RR"), "two different letters")
  expect_error(a1ToR1C1("A1", rc = "R1"), "two different letters")
  expect_error(a1ToR1C1("A1", origin = NA_character_), "single cell")
  expect_error(a1ToR1C1("A1", origin = c("A1", "B2")), "single cell")
  expect_error(a1ToR1C1("A1", origin = "$A"), "single cell")
  expect_error(a1ToR1C1("A1", origin = "A1:B2"), "Invalid Excel reference")
  # misplaced $ is not stripped silently ("A1$2" is not "A12")
  expect_error(a1ToR1C1("A1", origin = "A1$2"), "Invalid Excel reference")
  expect_error(a1ToR1C1("A1", origin = "XFE1"), "Column outside")
})
