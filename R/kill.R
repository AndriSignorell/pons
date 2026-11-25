
#' Terminate All Word or Excel Processes
#'
#' Forcefully terminates all running Microsoft Word (`wrdKill()`) or Excel
#' (`xlKill()`) processes on Windows, e.g. invisible instances left over
#' from an aborted script.
#'
#' @return Invisibly, the exit status returned by `taskkill`.
#'
#' @details
#' The functions call the Windows `taskkill` command with the `/F` option.
#' All running processes of the application are terminated immediately,
#' also those not started from R, and unsaved changes are lost. The
#' current pons session of the application is reset.
#'
#' @note Available on Windows only.
#'
#' @seealso [closeWrd()], [closeXl()] to close the current session normally.
#'
#' @examples
#' \dontrun{
#' wrdKill()
#' xlKill()
#' }
#'
#' @name officeKill
NULL


#' @rdname officeKill
#' @export
wrdKill <- function() {
  status <- .taskKill("WINWORD.EXE")
  .wrd_env$default <- NULL
  invisible(status)
}


#' @rdname officeKill
#' @export
xlKill <- function() {
  status <- .taskKill("EXCEL.EXE")
  .xl_env$default <- NULL
  invisible(status)
}


#' @noRd
.taskKill <- function(exe) {

  if (.Platform$OS.type != "windows")
    stop("available on Windows only", call. = FALSE)

  system2("taskkill", args = c("/F", "/IM", exe))
}
