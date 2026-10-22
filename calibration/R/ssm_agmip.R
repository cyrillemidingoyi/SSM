# Local graphics compatibility for CroPlotR 1.0.1 with ggplot2 >= 4.
# save_plot_pdf() extracts individual facets before arranging them. On the
# installed versions, rebuilding those extracted plots fails in ggh4x with
# a NULL PANEL. Export the original, unmodified plots, one per PDF page.
# Statistical code, minimizations, candidate selection and weights are
# unchanged; no installed package or namespace is modified.
ssm_run_protocol_agmip <- function(..., out_dir = getwd()) {
  # CroptimizR writes CSV reports internally. Execute in a temporary folder
  # because this workspace refuses CSV creation, and persist the reports as
  # native R objects. The returned calibration result remains unchanged.
  dir.create(out_dir, recursive = TRUE, showWarnings = FALSE)
  execution_dir <- tempfile("ssm-agmip-")
  dir.create(execution_dir)
  completed <- FALSE
  on.exit({
    if (completed) unlink(execution_dir, recursive = TRUE)
    else message("AgMIP interrupted; diagnostic files retained at: ", execution_dir)
  }, add = TRUE)
  protocol <- CroptimizR::run_protocol_agmip
  needs_export_fix <- packageVersion("CroPlotR") <= "1.0.1" &&
    packageVersion("ggplot2") >= "4.0.0"
  if (needs_export_fix) {
    local_env <- new.env(parent = environment(protocol))
    local_env$save_plot_pdf <- function(plot, out_dir, file_name = "Graphs", ...) {
      grDevices::pdf(file.path(out_dir, paste0(file_name, ".pdf")),
                     width = 11, height = 8.5)
      on.exit(grDevices::dev.off())
      for (p in plot) print(p)
      invisible(NULL)
    }
    environment(protocol) <- local_env
    message("PDF compatibility: export full CroPlotR plots without extracting facets.")
  }
  result <- protocol(..., out_dir = execution_dir)
  ssm_save_agmip_reports(execution_dir, out_dir)
  completed <- TRUE
  result
}

ssm_save_agmip_reports <- function(execution_dir, out_dir) {
  files <- list.files(execution_dir, recursive = TRUE, full.names = TRUE)
  csv_files <- files[grepl("\\.csv$", files, ignore.case = TRUE)]
  reports <- stats::setNames(lapply(csv_files, readLines, warn = FALSE),
    substring(csv_files, nchar(execution_dir) + 2L))
  saveRDS(reports, file.path(out_dir, "protocol_csv_reports.rds"))
  graphics <- files[grepl("\\.(pdf|png)$", files, ignore.case = TRUE)]
  # The same Windows restriction also refuses persistent PDF creation.
  # Preserve original graphics losslessly as raw vectors inside an RDS list.
  graphics_data <- stats::setNames(lapply(graphics, function(file) {
    readBin(file, what = "raw", n = file.info(file)$size)
  }), substring(graphics, nchar(execution_dir) + 2L))
  saveRDS(graphics_data, file.path(out_dir, "protocol_graphics.rds"))
  invisible(NULL)
}
