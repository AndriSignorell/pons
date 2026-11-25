# a fresh, empty temporary directory (removed with the session's tempdir)
tmpDir <- function() {
  d <- tempfile("pons")
  dir.create(d)
  d
}
