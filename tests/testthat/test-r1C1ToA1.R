# Tests for r1C1ToA1()

# -- absolute references ------------------------------------------------------

test_that("r1C1ToA1: absolute cells give $ references", {
  expect_identical(r1C1ToA1("R1C1"), "$A$1")
  expect_identical(r1C1ToA1("R5C2"), "$B$5")
  expect_identical(r1C1ToA1("R1048576C16384"), "$XFD$1048576")
})

test_that("r1C1ToA1: column numbers are converted to letters", {
  n <- c(26, 27, 52, 53, 702, 703, 16384)
  expect_identical(r1C1ToA1(paste0("R1C", n)),
                   paste0("$", c("Z", "AA", "AZ", "BA", "ZZ", "AAA", "XFD"),
                          "$1"))
})

test_that("r1C1ToA1: numbers never in scientific notation", {
  check <- function() {
    expect_identical(r1C1ToA1("R100000C1"), "$A$100000")
    expect_identical(r1C1ToA1("R[100000]C"), "A100001")
  }
  check()
  op <- options(scipen = -9)   # R >= 4.5 warns below -9
  on.exit(options(op), add = TRUE)
  check()
})


# -- relative and mixed references -------------------------------------------

test_that("r1C1ToA1: relative references are offsets from A1 by default", {
  expect_identical(r1C1ToA1("RC"), "A1")
  expect_identical(r1C1ToA1("R[4]C[1]"), "B5")
  expect_identical(r1C1ToA1("R[0]C[0]"), "A1")
})

test_that("r1C1ToA1: mixed references", {
  expect_identical(r1C1ToA1("R1C"), "A$1")
  expect_identical(r1C1ToA1("RC1"), "$A1")
  expect_identical(r1C1ToA1("R5C[1]"), "B$5")
  expect_identical(r1C1ToA1("R[4]C2"), "$B5")
})

test_that("r1C1ToA1: origin shifts relative but not absolute references", {
  expect_identical(r1C1ToA1("R[-2]C[-2]", origin = "C3"), "A1")
  expect_identical(r1C1ToA1("RC", origin = "C3"), "C3")
  expect_identical(r1C1ToA1("R1C1", origin = "C3"), "$A$1")
  expect_identical(r1C1ToA1("R[-2]C[-2]", origin = "$C$3"), "A1")
})


# -- ranges, rows and columns -------------------------------------------------

test_that("r1C1ToA1: cell ranges", {
  expect_identical(r1C1ToA1("R5C3:R20C28"), "$C$5:$AB$20")
  expect_identical(r1C1ToA1("R[4]C[2]:R[19]C[27]"), "C5:AB20")
})

test_that("r1C1ToA1: entire columns and rows", {
  expect_identical(r1C1ToA1("C1:C3"), "$A:$C")
  expect_identical(r1C1ToA1("C:C[2]"), "A:C")
  expect_identical(r1C1ToA1("R1:R10"), "$1:$10")
  expect_identical(r1C1ToA1("R:R[9]"), "1:10")
})


# -- sheets, identifiers, case ------------------------------------------------

test_that("r1C1ToA1: sheet prefixes are kept unchanged", {
  expect_identical(r1C1ToA1("Sheet1!R1C1"), "Sheet1!$A$1")
  expect_identical(r1C1ToA1("'Data 2025'!R1C1:R500C24"),
                   "'Data 2025'!$A$1:$X$500")
  expect_identical(r1C1ToA1("'a!b'!R1C1"), "'a!b'!$A$1")
  expect_identical(r1C1ToA1("Sheet1:Sheet3!R1C1"), "Sheet1:Sheet3!$A$1")
  expect_error(r1C1ToA1("Sheet1!R1C1:Sheet1!R2C2"), "one sheet prefix")
})

test_that("r1C1ToA1: rc identifiers and lower case", {
  expect_identical(r1C1ToA1("Z5S2", rc = "ZS"), "$B$5")
  expect_identical(r1C1ToA1("z[4]s[1]", rc = "ZS"), "B5")
  expect_identical(r1C1ToA1("L5C2", rc = "LC"), "$B$5")
  expect_identical(r1C1ToA1("r5c2"), "$B$5")
  expect_error(r1C1ToA1("R5C2", rc = "ZS"), "Invalid Excel reference")
})


# -- round trip ---------------------------------------------------------------

test_that("r1C1ToA1 reverses a1ToR1C1", {
  x <- c("A1", "$B$5", "A$1", "$A1", "C3:F20", "$C$5:$AB$20",
         "$A:$C", "A:C", "$1:$10", "1:10", "XFD1048576",
         "Sheet1!$A$1", "'Data 2025'!B2:C3")
  for (o in c("A1", "D4", "XFD1048576"))
    expect_identical(r1C1ToA1(a1ToR1C1(x, origin = o), origin = o), x,
                     info = o)
  expect_identical(
    r1C1ToA1(a1ToR1C1(x, rc = "ZS"), rc = "ZS"), x)
})


# -- vector input -------------------------------------------------------------

test_that("r1C1ToA1: vectorised, NA and empty strings kept", {
  r <- r1C1ToA1(c("RC", "R5C2", NA, "", " R1C1 "))
  expect_identical(r, c("A1", "$B$5", NA, "", "$A$1"))
  expect_null(names(r))
  expect_identical(r1C1ToA1(character(0)), character(0))
})


# -- invalid references -------------------------------------------------------

test_that("r1C1ToA1: references outside the sheet are errors", {
  expect_error(r1C1ToA1("R[-1]C"), "Row outside")
  expect_error(r1C1ToA1("RC[-1]"), "Column outside")
  expect_error(r1C1ToA1("R0C1"), "Row outside")
  expect_error(r1C1ToA1("R1C16385"), "Column outside")
  expect_error(r1C1ToA1("R1048577C1"), "Row outside")
  expect_error(r1C1ToA1("R[1]C", origin = "A1048576"), "Row outside")
})

test_that("r1C1ToA1: malformed references and ranges are errors", {
  expect_error(r1C1ToA1("X1"), "Invalid Excel reference")
  expect_error(r1C1ToA1("R1C1R"), "Invalid Excel reference")
  expect_error(r1C1ToA1("R[1.5]C"), "Invalid Excel reference")
  expect_error(r1C1ToA1("R12345678C1"), "Invalid Excel reference")
  expect_error(r1C1ToA1("R1C1:"), "Invalid Excel range")
  expect_error(r1C1ToA1("R1C1:R2C2:R3C3"), "Invalid Excel range")
  expect_error(r1C1ToA1("R1"), "must be given as a range")
  expect_error(r1C1ToA1("C"), "must be given as a range")
  expect_error(r1C1ToA1("R1C1:C2"), "same kind")
})

test_that("r1C1ToA1: invalid arguments are errors", {
  expect_error(r1C1ToA1(1), "character vector")
  expect_error(r1C1ToA1("RC", rc = "RR"), "two different letters")
  expect_error(r1C1ToA1("RC", rc = "R"), "two different letters")
  expect_error(r1C1ToA1("RC", origin = NA_character_), "single cell")
  expect_error(r1C1ToA1("RC", origin = "$A"), "single cell")
  expect_error(r1C1ToA1("RC", origin = "A1:B2"), "Invalid Excel reference")
  expect_error(r1C1ToA1("RC", origin = "A1$2"), "Invalid Excel reference")
  expect_error(r1C1ToA1("RC", origin = "XFE1"), "Column outside")
})
