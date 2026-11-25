# Tests for xlDateToDate() and xlDateToPOSIXct()

test_that("xlDateToDate: 1900 date system around the leap year bug", {
  expect_identical(
    xlDateToDate(c(1, 59, 61, 45658)),
    as.Date(c("1900-01-01", "1900-02-28", "1900-03-01", "2025-01-01")))
})

test_that("xlDateToDate: time of day is dropped", {
  expect_identical(xlDateToDate(45658.99), as.Date("2025-01-01"))
  expect_identical(xlDateToDate(45658L), as.Date("2025-01-01"))
})

test_that("xlDateToDate: time-only serials are dated 1899-12-31", {
  expect_identical(xlDateToDate(c(0, 0.5)), as.Date(c("1899-12-31",
                                                      "1899-12-31")))
})

test_that("xlDateToDate: 1904 date system", {
  expect_identical(xlDateToDate(0, xl1904 = TRUE), as.Date("1904-01-01"))
  expect_identical(xlDateToDate(45658 - 1462, xl1904 = TRUE),
                   as.Date("2025-01-01"))
  # 1904 is a real leap year, serial 60 is valid there
  expect_identical(xlDateToDate(59:60, xl1904 = TRUE),
                   as.Date(c("1904-02-29", "1904-03-01")))
})

test_that("xlDateToDate: both systems agree on the same day", {
  d <- c(1500, 30000, 45658)
  expect_identical(xlDateToDate(d), xlDateToDate(d - 1462, xl1904 = TRUE))
})

test_that("xlDateToPOSIXct: time of day", {
  expect_equal(xlDateToPOSIXct(45658.75),
               as.POSIXct("2025-01-01 18:00:00", tz = "UTC"))
  expect_equal(xlDateToPOSIXct(0.25),
               as.POSIXct("1899-12-31 06:00:00", tz = "UTC"))
})

test_that("xlDateToPOSIXct: rounded to milliseconds", {
  # 23:59:59.9999 rounds up to midnight
  expect_equal(xlDateToPOSIXct(45658 + 86399.9999 / 86400),
               as.POSIXct("2025-01-02", tz = "UTC"))
  expect_equal(as.numeric(xlDateToPOSIXct(45658 + 1.5 / 86400)) %% 60, 1.5)
})

test_that("xlDateToPOSIXct: clock time is kept in another time zone", {
  r <- xlDateToPOSIXct(45658.75, tz = "Europe/Zurich")
  expect_identical(attr(r, "tzone"), "Europe/Zurich")
  expect_identical(format(r, "%Y-%m-%d %H:%M"), "2025-01-01 18:00")
})

test_that("xlDate: invalid serials give NA with a warning", {
  expect_warning(r <- xlDateToDate(c(59, 60, 61)), "1900-02-29")
  expect_identical(r, as.Date(c("1900-02-28", NA, "1900-03-01")))
  expect_warning(r <- xlDateToPOSIXct(60.5), "1900-02-29")
  expect_true(is.na(r))
  expect_warning(r <- xlDateToDate(-1), "negative")
  expect_true(is.na(r))
})

test_that("xlDate: NA stays NA without warning", {
  expect_no_warning(r <- xlDateToDate(c(1, NA)))
  expect_identical(r, as.Date(c("1900-01-01", NA)))
  expect_length(xlDateToPOSIXct(numeric(0)), 0L)
})

test_that("xlDate: invalid arguments are errors", {
  expect_error(xlDateToDate("45658"), "numeric")
  expect_error(xlDateToDate(1, xl1904 = NA), "TRUE or FALSE")
  expect_error(xlDateToPOSIXct(1, xl1904 = c(TRUE, FALSE)), "TRUE or FALSE")
})
