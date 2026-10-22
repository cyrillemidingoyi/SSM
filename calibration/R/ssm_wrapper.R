# CroptimizR wrapper for the SSM command-line models (ssm batch).
#
#   source("calibration/R/ssm_wrapper.R")
#   options <- ssm_options(situations = ssm_read_situations("calibration/data/situations.csv"))
#   res <- ssm_wrapper(options, param_values = c(PLAPOW = 2.1), var = c("LAI", "WGRN"))
#
# One call of ssm_wrapper() runs every requested situation in a single
# `ssm batch` process (parallel, workbooks loaded once) and returns the
# results in the CroptimizR format: list(sim_list = <named list of
# data.frames with a POSIXct Date column>, error = <logical>).

# ---------------------------------------------------------------------------
# Locating the CLI and the data

ssm_find_exe <- function(project_dir = ssm_project_dir()) {
  candidates <- c(
    Sys.getenv("SSM_EXE", unset = NA),
    unname(Sys.which("ssm")),
    file.path(project_dir, "publish", "linux-x64", "ssm"),
    file.path(project_dir, "SsmCli", "bin", "Release", "net9.0", "ssm"),
    file.path(project_dir, "publish", "win-x64", "ssm.exe"),
    file.path(project_dir, "SsmCli", "bin", "Release", "net9.0", "ssm.exe")
  )
  candidates <- candidates[!is.na(candidates) & nzchar(candidates)]
  found <- candidates[file.exists(candidates)]
  if (length(found) == 0L) {
    stop("ssm executable not found: build SsmCli, install `ssm` or set SSM_EXE")
  }
  normalizePath(found[1])
}

ssm_project_dir <- function() {
  dir <- normalizePath(getwd())
  repeat {
    if (dir.exists(file.path(
      dir, "data", "workbooks"
    )) &&
      dir.exists(file.path(dir, "SsmCli"))) {
      return(dir)
    }
    parent <- dirname(dir)
    if (parent == dir) break
    dir <- parent
  }
  env <- Sys.getenv("SSM_PROJECT", unset = "")
  if (nzchar(env)) {
    return(normalizePath(env))
  }
  stop("SSM project directory not found:
      run from inside the project or set SSM_PROJECT")
}

# Runs the CLI, returns stdout; stops with the CLI message on usage errors.
ssm_call <- function(exe, args, allow_status = 0L) {
  out <- suppressWarnings(system2(exe, args, stdout = TRUE, stderr = TRUE))
  status <- attr(out, "status")
  if (is.null(status)) status <- 0L
  if (!status %in% allow_status) {
    stop(
      "ssm ", paste(args[1], collapse = " "), " failed (exit ", status, "):\n",
      paste(out, collapse = "\n")
    )
  }
  structure(out, status = status)
}

# ---------------------------------------------------------------------------
# Situations, parameters

#' Situations table: one row per simulated situation.
#'
#' Required columns: `situation` (unique id) and `workbook` (slug or
#' directory). Columns whose name contains `!` or `:` are cell references of
#' the CLI (`Run:Sowing year`, `Run!B9`...) whose value is set for that
#' situation; empty cells keep the workbook value. Any other column is
#' descriptive (`site`, `year`, `cultivar`, `comment`...).
ssm_read_situations <- function(file) {
  situations <- utils::read.csv(file,
    check.names = FALSE, stringsAsFactors = FALSE,
    na.strings = c("", "NA"), colClasses = "character"
  )
  ssm_check_situations(situations)
}

ssm_check_situations <- function(situations) {
  required <- c("situation", "workbook")
  missing <- setdiff(required, names(situations))
  if (length(missing)) stop("situations: missing column(s) ", paste(missing, collapse = ", "))
  if (anyDuplicated(situations$situation)) stop("situations: duplicated situation ids")
  situations
}

ssm_reference_columns <- function(situations) {
  refs <- setdiff(names(situations), c("situation", "workbook"))
  refs[grepl("[!:]", refs)]
}

# Fills the {column} placeholders of a reference template with the values of
# one situation: "Crop!H{Run!E8}" -> "Crop!H72" for a situation whose crop row
# (column Run!E8) is 72. A reference without placeholder is returned as is.
ssm_resolve_reference <- function(template, situation_row) {
  out <- template
  for (key in regmatches(template, gregexpr("\\{[^}]+\\}", template))[[1]]) {
    col <- substr(key, 2, nchar(key) - 1)
    value <- situation_row[[col]]
    if (is.null(value) || is.na(value) || !nzchar(value)) {
      stop("reference ", template, ": situation ", situation_row$situation, " has no value for column ", col)
    }
    out <- sub(key, value, out, fixed = TRUE)
  }
  out
}

#' Named parameters of a workbook, from `ssm params`.
#'
#' Returns a data.frame with columns `name` (usable as a CroptimizR parameter
#' name), `reference` (passed to the CLI), `sheet`, `label`, `cell` and the
#' numeric default `value`. Only numeric parameters are kept. Labels that are
#' not syntactic R names, or that appear in several sheets, are prefixed with
#' the sheet name (`Run.Sowing.year`).
ssm_param_table <- function(workbook,
                            sheets = "Crops",
                            exe = ssm_find_exe(), data_dir = NULL) {
  tables <- lapply(sheets, function(sheet) {
    args <- c("params", workbook, "--sheet", shQuote(sheet))
    if (!is.null(data_dir)) args <- c(args, "--data", shQuote(data_dir))
    out <- ssm_call(exe, args)
    utils::read.csv(text = out, stringsAsFactors = FALSE, check.names = FALSE, colClasses = "character")
  })
  table <- do.call(rbind, tables)
  table$value <- suppressWarnings(as.numeric(table$value))
  table <- table[!is.na(table$value), , drop = FALSE]
  label <- table$name
  clash <- label %in% label[duplicated(label)] | make.names(label) != label
  name <- ifelse(clash, make.names(paste(table$sheet, label, sep = ".")), label)
  data.frame(
    name = name, reference = table$reference, sheet = table$sheet, label = label,
    cell = table$cell, value = table$value, stringsAsFactors = FALSE, row.names = NULL
  )
}

#' Parameters of one row of a sheet organised with one item per row and one
#' parameter per column (SSM-iCrop2: sheets Crop, Soil, Manag, Location).
#'
#' The parameter names are the headers of `header_row`; the values and the
#' references (`Crop!AC72`) are those of `row`. Text columns are dropped.
#' Reads the extracted sheet (data/workbooks/<workbook>/sheets/<sheet>.csv).
#' @param row the row whose values are read (defaults of the parameters).
#' @param row_template optional text written instead of the row number in the
#'   references, e.g. "{Run!E8}": each situation then writes the parameter in
#'   the row given by its own column Run!E8 (several cultivars, see
#'   ssm_resolve_reference).
ssm_param_table_row <- function(workbook, sheet, row, header_row = 4L, row_template = NULL,
                                data_dir = file.path(ssm_project_dir(), "data", "workbooks")) {
  file <- file.path(data_dir, workbook, "sheets", paste0(sheet, ".csv"))
  if (!file.exists(file)) stop("sheet not found: ", file)
  # blank.lines.skip = FALSE keeps the row numbers of the sheet
  width <- max(utils::count.fields(file, sep = ",", quote = "\"", blank.lines.skip = FALSE), na.rm = TRUE)
  lines <- utils::read.csv(file,
    header = FALSE, stringsAsFactors = FALSE, colClasses = "character",
    na.strings = character(), fill = TRUE, blank.lines.skip = FALSE,
    col.names = paste0("V", seq_len(width))
  )
  header <- trimws(unlist(lines[header_row, ]))
  values <- suppressWarnings(as.numeric(unlist(lines[row, ])))
  keep <- nzchar(header) & !is.na(values)
  cols <- which(keep)
  letters_of <- function(n) {
    s <- character(length(n))
    for (k in seq_along(n)) {
      m <- n[k]
      out <- ""
      while (m > 0) {
        r <- (m - 1) %% 26
        out <- paste0(LETTERS[r + 1], out)
        m <- (m - 1) %/% 26
      }
      s[k] <- out
    }
    s
  }
  label <- header[cols]
  name <- make.names(label, unique = TRUE)
  ref_row <- if (is.null(row_template)) row else row_template
  data.frame(
    name = name, reference = paste0(sheet, "!", letters_of(cols), ref_row), sheet = sheet,
    label = label, cell = paste0(sheet, "!", letters_of(cols), row), value = values[cols],
    stringsAsFactors = FALSE, row.names = NULL
  )
}

#' Parameters arranged vertically, with one cultivar per column (iCrop3).
#' column accepts an Excel letter or a positive column number.
#' label_column selects the labels for the crop family (A for wheat,
#' N for legumes, Z for maize in SSM_allcrop_fababean_may2020).
#' column_template, e.g. "{crop_column}", uses Excel letters supplied by
#' each situation in the descriptive crop_column field.
ssm_param_table_column <- function(workbook, sheet = "Crop", column,
                                   label_column = 1L, column_template = NULL,
                                   data_dir = file.path(ssm_project_dir(), "data", "workbooks")) {
  index <- function(x) {
    if (length(x) != 1L || is.na(x)) stop("expected one Excel column")
    if (is.character(x) && grepl("^[A-Za-z]+$", x)) {
      n <- 0
      for (v in utf8ToInt(toupper(x))) n <- n * 26 + v - 64
    } else n <- suppressWarnings(as.numeric(x))
    if (is.na(n) || n < 1 || n != floor(n) || n > 16384) stop("invalid Excel column: ", x)
    as.integer(n)
  }
  letter <- function(n) {
    out <- ""
    while (n > 0L) {
      out <- paste0(LETTERS[(n - 1L) %% 26L + 1L], out)
      n <- (n - 1L) %/% 26L
    }
    out
  }
  col <- index(column)
  labels <- index(label_column)
  file <- file.path(data_dir, workbook, "sheets", paste0(sheet, ".csv"))
  width <- max(utils::count.fields(file, sep = ",", quote = "\"", blank.lines.skip = FALSE), na.rm = TRUE)
  if (max(col, labels) > width) stop("column outside sheet: ", sheet)
  lines <- utils::read.csv(file, header = FALSE, colClasses = "character",
    na.strings = character(), fill = TRUE, blank.lines.skip = FALSE,
    col.names = paste0("V", seq_len(width)))
  raw <- trimws(lines[[labels]])
  # Explicit parameter labels prevent row counters and headings being parameters.
  keep <- grepl("[=:]\\s*$", raw)
  values <- suppressWarnings(as.numeric(lines[[col]]))
  keep <- keep & !is.na(values)
  rows <- which(keep)
  label <- trimws(sub("[=:]\\s*$", "", raw[rows]))
  column_ref <- if (is.null(column_template)) letter(col) else column_template
  data.frame(name = make.names(label, unique = TRUE),
    reference = paste0(sheet, "!", column_ref, rows), sheet = sheet, label = label,
    cell = paste0(sheet, "!", letter(col), rows), value = values[rows],
    stringsAsFactors = FALSE, row.names = NULL)
}

#' Parameter table for several cultivars of a sheet with one cultivar per row
#' (SSM-iCrop2 Crop sheet).
#'
#' Cultivar parameters get one name per cultivar, `<parameter>.<cultivar>`
#' (e.g. `tuHAR.Wheat_Irr` -> `Crop!H72`): CroptimizR estimates them as
#' separate parameters, each one only acting on the situations of its
#' cultivar. Species parameters keep a single name and a template reference
#' (`IRUE` -> `Crop!AC{Run!E8}`): the same value is written in the row of the
#' cultivar of each situation. Unlike `sit_list`, this layout is compatible
#' with the selection of candidate parameters.
#'
#' @param cultivars named integer vector: cultivar name -> row of the sheet.
#' @param cultivar_params parameters estimated per cultivar.
#' @param species_params parameters shared by all cultivars; their default
#'   values must be equal in all cultivar rows.
#' @param row_template column of the situations giving their cultivar row.
#'   With layout="column", supply a template of Excel letters, e.g.
#'   "{crop_column}", and set label_column for the crop family.
#' @param layout cultivar positions are rows (iCrop2) or columns (iCrop3).
ssm_cultivar_param_table <- function(workbook, sheet, cultivars, cultivar_params, species_params = character(),
                                     row_template = "{Run!E8}", header_row = 4L,
                                     data_dir = file.path(ssm_project_dir(), "data", "workbooks"),
                                     layout = c("row", "column"), label_column = 1L) {
  layout <- match.arg(layout)
  tables <- lapply(names(cultivars), function(cv) {
    t <- if (layout == "row") {
      ssm_param_table_row(workbook, sheet, row = cultivars[[cv]], header_row = header_row, data_dir = data_dir)
    } else {
      ssm_param_table_column(workbook, sheet, column = cultivars[[cv]], label_column = label_column, data_dir = data_dir)
    }
    unknown <- setdiff(c(cultivar_params, species_params), t$name)
    if (length(unknown)) stop("unknown parameter(s) in ", sheet, " row ", cultivars[[cv]], ": ", paste(unknown, collapse = ", "))
    t$cultivar <- cv
    t
  })
  rows <- list()
  for (t in tables) {
    sel <- t[t$name %in% cultivar_params, ]
    rows[[length(rows) + 1]] <- data.frame(
      name = paste(sel$name, t$cultivar[1], sep = "."), parameter = sel$name, cultivar = t$cultivar[1],
      type = "cultivar", reference = sel$reference, value = sel$value, stringsAsFactors = FALSE
    )
  }
  for (p in species_params) {
    values <- vapply(tables, function(t) t$value[t$name == p], numeric(1))
    if (length(unique(values)) > 1L) {
      stop("species parameter ", p, " has different values in the cultivar rows: ", paste(values, collapse = ", "))
    }
    reference <- tables[[1]]$reference[tables[[1]]$name == p]
    shared_reference <- if (layout == "row") {
      paste0(sub("[0-9]+$", "", reference), row_template)
    } else {
      paste0(sheet, "!", row_template, sub("^.*![A-Z]+", "", reference))
    }
    rows[[length(rows) + 1]] <- data.frame(
      name = p, parameter = p, cultivar = NA_character_, type = "species",
      reference = shared_reference, value = values[1], stringsAsFactors = FALSE
    )
  }
  out <- do.call(rbind, rows)
  rownames(out) <- NULL
  out
}

# ---------------------------------------------------------------------------
# Model options

#' Options for ssm_wrapper().
#'
#' @param situations situations table (see ssm_read_situations).
#' @param param_table parameter table (see ssm_param_table); maps CroptimizR
#'   parameter names to CLI references. Names absent from the table are used
#'   as references directly when they contain ':' or '!'.
#' @param summary_vars named character vector mapping derived variables to
#'   summary cells written by the macro. They are returned as constant columns
#'   (same value every day). Default (NULL): without `yearly_table`, the days
#'   after sowing to each stage of the SSM crop models (ppm, wlm, nlm,
#'   nlm_layer), `ssm_default_summary_vars`; with `yearly_table`, none.
#' @param extend_dates optional named list (by situation) of POSIXct dates the
#'   simulated table must cover. Dates after the last simulated day (e.g. a
#'   harvest measured after the simulated maturity) are filled with the values
#'   of the last simulated day. ssm_obs_dates(obs_list) builds it.
#' @param parallel simultaneous simulations (default: CLI default, all CPUs).
#' @param work_dir directory for plans and outputs (default: a temporary one).
#' @param keep_runs keep the plan and outputs of every call (debugging).
#' @param table daily table of the workbook (CLI --table), e.g. "DailyO" for
#'   SSM-iCrop2; NULL keeps the CLI default (Outputs, otherwise YearlyO).
#' @param yearly_table sheet with one row per season and one named column per
#'   result, e.g. "YearlyO" for SSM-iCrop2 and SSM-iCrop2N. Every column
#'   becomes a variable that can be requested by its header name (`dtHAR`,
#'   `MXLAI`, `NGRN`...), read on row 2: the row of a situation simulated as
#'   one scenario over one year. Names also present in the daily table keep
#'   their daily values; non-syntactic names are converted with make.names
#'   (`E/ET` -> `E.ET`). Variables of `summary_vars` take precedence.
ssm_options <- function(situations,
                        param_table = NULL,
                        summary_vars = NULL,
                        table = NULL,
                        yearly_table = NULL,
                        extend_dates = NULL,
                        exe = ssm_find_exe(),
                        data_dir = NULL,
                        parallel = NULL,
                        work_dir = NULL,
                        keep_runs = FALSE,
                        verbose = FALSE) {
  situations <- ssm_check_situations(situations)
  # The SSM stage cells (Run!G8...) only make sense for the SSM workbooks.
  if (is.null(summary_vars)) summary_vars <- if (is.null(yearly_table)) ssm_default_summary_vars else character()
  if (is.null(work_dir)) work_dir <- tempfile("ssm-wrapper-")
  dir.create(work_dir, recursive = TRUE, showWarnings = FALSE)
  options <- list(
    exe = exe, data_dir = data_dir, situations = situations, param_table = param_table,
    summary_vars = summary_vars, extend_dates = extend_dates, parallel = parallel, table = table,
    work_dir = normalizePath(work_dir), keep_runs = keep_runs, verbose = verbose,
    call_count = new.env()
  )
  options$call_count$n <- 0L
  # Probe run: checks the situations and lists the daily variables.
  probe <- ssm_run_plan(options, ssm_build_plan(options, situations$situation[1], NULL), vars = NULL)
  if (any(probe$status$status != "ok")) {
    stop(
      "probe simulation of situation ", situations$situation[1], " failed: ",
      paste(probe$status$message, collapse = "; ")
    )
  }
  # numeric columns only (SSM-iCrop2 repeats the scenario, soil and crop names daily)
  candidates <- setdiff(names(probe$daily), c("id", ssm_key_columns))
  numeric <- vapply(candidates, function(v) {
    x <- probe$daily[[v]]
    x <- x[!is.na(x) & nzchar(as.character(x))]
    length(x) > 0L && !anyNA(suppressWarnings(as.numeric(x)))
  }, logical(1))
  options$daily_vars <- candidates[numeric]
  if (!is.null(yearly_table)) {
    yearly <- ssm_yearly_vars(situations, yearly_table, data_dir, exclude = options$daily_vars)
    options$summary_vars <- c(summary_vars, yearly[setdiff(names(yearly), names(summary_vars))])
  }
  options
}

# Header of a sheet of an extracted workbook (slug or directory).
ssm_sheet_header <- function(workbook, sheet, row = 1L, data_dir = NULL) {
  dir <- if (file.exists(file.path(workbook, "manifest.json"))) workbook else {
    file.path(if (is.null(data_dir)) file.path(ssm_project_dir(), "data", "workbooks") else data_dir, workbook)
  }
  manifest <- jsonlite::fromJSON(file.path(dir, "manifest.json"), simplifyVector = FALSE)
  entry <- Filter(function(x) identical(x$name, sheet) || identical(x$codeName, sheet), manifest$sheets)
  if (length(entry) == 0L) stop("no sheet ", sheet, " in workbook ", workbook)
  file <- file.path(dir, entry[[1]]$file)
  width <- max(utils::count.fields(file, sep = ",", quote = "\"", blank.lines.skip = FALSE), na.rm = TRUE)
  lines <- utils::read.csv(file, header = FALSE, stringsAsFactors = FALSE, colClasses = "character",
                           na.strings = character(), fill = TRUE, blank.lines.skip = FALSE,
                           col.names = paste0("V", seq_len(width)), nrows = row)
  trimws(sub("^'", "", unlist(lines[row, ])))
}

# Variables of a yearly table: header name -> "Sheet!<column>2".
ssm_yearly_vars <- function(situations, sheet, data_dir = NULL, exclude = character()) {
  workbooks <- unique(situations$workbook)
  headers <- lapply(workbooks, ssm_sheet_header, sheet = sheet, data_dir = data_dir)
  if (length(unique(headers)) > 1L) {
    stop("the ", sheet, " sheets of the workbooks of the situations have different columns: ",
         paste(workbooks, collapse = ", "), "; use one workbook per set of model options")
  }
  header <- headers[[1]]
  letters_of <- function(n) {
    out <- ""
    while (n > 0) {
      r <- (n - 1) %% 26
      out <- paste0(LETTERS[r + 1], out)
      n <- (n - 1) %/% 26
    }
    out
  }
  cols <- which(nzchar(header))
  name <- make.names(header[cols], unique = TRUE)
  keep <- !name %in% c(exclude, ssm_key_columns, ssm_text_columns)
  stats::setNames(vapply(cols[keep], function(k) paste0(sheet, "!", letters_of(k), "2"), ""), name[keep])
}

ssm_default_summary_vars <- c(
  DTEMR = "Run!G8", # days to emergence
  DTTLM = "Run!G9", # days to termination of leaf growth
  DTBSG = "Run!G10", # days to beginning of seed growth
  DTTSG = "Run!G11", # days to termination of seed growth
  DTMAT = "Run!G12" # days to maturity
)

ssm_key_columns <- c("sName", "Yr", "Year", "Pyear", "DOY", "Pdoy", "DAP")

# Text columns of the SSM-iCrop2 tables (names of the scenario inputs).
ssm_text_columns <- c("Location", "Manag", "Soil", "Crop")


# Dates of the observations, per situation, for ssm_options(extend_dates = ).
ssm_obs_dates <- function(obs_list) lapply(obs_list, function(x) x$Date)

# ---------------------------------------------------------------------------
# Plans and runs

# Plan rows for `situation`, with parameter values applied on top of the
# situation inputs. `param_values`: named vector, or data.frame/tibble with
# optionally a `situation` column (values per situation, as CroptimizR passes
# them when parameters depend on groups of situations).
ssm_build_plan <- function(model_options, situation, param_values) {
  sit <- model_options$situations
  unknown <- setdiff(situation, sit$situation)
  if (length(unknown)) stop("unknown situation(s): ", paste(unknown, collapse = ", "))
  sit <- sit[match(situation, sit$situation), , drop = FALSE]
  refs <- ssm_reference_columns(sit)
  plan <- data.frame(id = sit$situation, workbook = sit$workbook, stringsAsFactors = FALSE, check.names = FALSE)
  for (r in refs) plan[[r]] <- sit[[r]]

  if (!is.null(param_values) && length(param_values) > 0L) {
    per_situation <- is.data.frame(param_values) && "situation" %in% names(param_values)
    values <- if (is.data.frame(param_values)) as.data.frame(param_values) else as.list(param_values)
    pnames <- names(values)[names(values) != "situation"]
    if (anyDuplicated(pnames)) {
      stop(
        "parameter(s) given twice: ", paste(unique(pnames[duplicated(pnames)]), collapse = ", "),
        " (e.g. both estimated or in param_info and in forced_param_values)"
      )
    }
    for (p in pnames) {
      template <- ssm_param_reference(model_options, p)
      value <- if (per_situation) {
        values[[p]][match(plan$id, values$situation)]
      } else {
        rep(as.numeric(values[[p]])[1], nrow(plan))
      }
      text <- ifelse(is.na(value), NA_character_, sprintf("%.15g", as.numeric(value)))
      # one reference per situation (templates such as Crop!H{Run!E8})
      cells <- vapply(seq_len(nrow(plan)), function(i) ssm_resolve_reference(template, sit[i, , drop = FALSE]), "")
      for (cell in unique(cells)) {
        rows <- cells == cell & !is.na(text)
        if (!any(rows)) next
        if (is.null(plan[[cell]])) plan[[cell]] <- NA_character_
        plan[[cell]][rows] <- text[rows]
      }
    }
  }
  plan
}

ssm_param_reference <- function(model_options, name) {
  table <- model_options$param_table
  if (!is.null(table)) {
    i <- match(name, table$name)
    if (!is.na(i)) {
      return(table$reference[i])
    }
  }
  if (grepl("[!:]", name)) {
    return(name)
  }
  stop("parameter '", name, "' is not in the parameter table and is not a cell reference")
}

ssm_run_plan <- function(model_options, plan, vars) {
  model_options$call_count$n <- model_options$call_count$n + 1L
  run_dir <- file.path(model_options$work_dir, sprintf("call_%06d", model_options$call_count$n))
  dir.create(run_dir, recursive = TRUE, showWarnings = FALSE)
  on.exit(if (!model_options$keep_runs) unlink(run_dir, recursive = TRUE), add = TRUE)

  plan_file <- file.path(run_dir, "plan.csv")
  utils::write.csv(plan, plan_file, row.names = FALSE, na = "")
  out_dir <- file.path(run_dir, "out")
  args <- c("batch", shQuote(plan_file), "--out", shQuote(out_dir), "--quiet")
  if (length(vars)) args <- c(args, "--vars", shQuote(paste(vars, collapse = ",")))
  if (!is.null(model_options$data_dir)) args <- c(args, "--data", shQuote(model_options$data_dir))
  if (!is.null(model_options$parallel)) args <- c(args, "--parallel", model_options$parallel)
  if (!is.null(model_options$table)) args <- c(args, "--table", shQuote(model_options$table))
  ssm_call(model_options$exe, args, allow_status = c(0L, 2L))

  read <- function(f) {
    utils::read.csv(file.path(out_dir, f),
      stringsAsFactors = FALSE,
      check.names = FALSE, na.strings = ""
    )
  }
  list(
    daily = read("daily.csv"),
    summary = read("summary.csv"),
    status = utils::read.csv(file.path(out_dir, "status.csv"),
      stringsAsFactors = FALSE,
      colClasses = "character", na.strings = character()
    )
  )
}

# ---------------------------------------------------------------------------
# Using calibrated values

#' Writes calibrated parameter values in three forms, in `out_dir`:
#'
#' * `calibrated_cells.csv`: each workbook cell to change (parameter, cell,
#'   value). A species parameter appears once per cultivar row it is written in.
#' * `calibrated_set.txt`: the same cells as `--set` options for `ssm run`,
#'   quoted for Bash.
#' * `calibrated_plan.csv`: a plan for `ssm batch` that simulates every
#'   situation with the calibrated values.
#'
#' @param values named vector of parameter values (CroptimizR final_values),
#'   parameters absent from it keep their workbook value.
#' @param situation situations of the plan (default: all).
ssm_write_calibrated <- function(model_options, values, out_dir, situation = NULL) {
  if (is.null(situation)) situation <- model_options$situations$situation
  dir.create(out_dir, recursive = TRUE, showWarnings = FALSE)
  plan <- ssm_build_plan(model_options, situation, values)
  utils::write.csv(plan, file.path(out_dir, "calibrated_plan.csv"), row.names = FALSE, na = "")

  sit <- model_options$situations[match(situation, model_options$situations$situation), , drop = FALSE]
  cells <- do.call(rbind, lapply(names(values), function(p) {
    template <- ssm_param_reference(model_options, p)
    refs <- unique(vapply(seq_len(nrow(sit)), function(i) ssm_resolve_reference(template, sit[i, , drop = FALSE]), ""))
    data.frame(parameter = p, cell = refs, value = sprintf("%.6g", values[[p]]), stringsAsFactors = FALSE)
  }))
  utils::write.csv(cells, file.path(out_dir, "calibrated_cells.csv"), row.names = FALSE)
  writeLines(sprintf("--set '%s=%s'", cells$cell, cells$value), file.path(out_dir, "calibrated_set.txt"))
  invisible(list(cells = cells, plan = plan))
}

# ---------------------------------------------------------------------------
# The CroptimizR wrapper

#' Model wrapper for CroptimizR (estim_param, run_protocol_agmip).
#'
#' @param model_options result of ssm_options().
#' @param param_values named vector or data.frame (see ssm_build_plan).
#' @param situation situations to simulate (default: all).
#' @param var variables to return (default: all daily and summary variables).
#'   Daily variables are columns of the Outputs sheet (LAI, WTOP, WGRN...);
#'   summary variables are the names of model_options$summary_vars.
#' @param dates optional POSIXct dates to keep.
#' @param sit_var_dates_mask accepted for compatibility, not used: all dates are returned.
ssm_wrapper <- function(model_options, param_values = NULL, situation = NULL, var = NULL,
                        dates = NULL, sit_var_dates_mask = NULL) {
  if (is.null(situation)) situation <- model_options$situations$situation
  summary_names <- names(model_options$summary_vars)
  if (is.null(var)) var <- c(model_options$daily_vars, summary_names)
  unknown <- setdiff(var, c(model_options$daily_vars, summary_names))
  if (length(unknown)) {
    stop(
      "unknown variable(s): ", paste(unknown, collapse = ", "),
      "\n  daily: ", paste(model_options$daily_vars, collapse = ", "),
      "\n  summary: ", paste(summary_names, collapse = ", ")
    )
  }
  daily_vars <- intersect(var, model_options$daily_vars)
  summary_req <- intersect(var, summary_names)
  # At least one daily variable is needed to get the simulated dates.
  cli_vars <- if (length(daily_vars)) daily_vars else model_options$daily_vars[1]

  plan <- ssm_build_plan(model_options, situation, param_values)
  run <- ssm_run_plan(model_options, plan, cli_vars)

  failed <- run$status$id[run$status$status != "ok"]
  if (length(failed) && model_options$verbose) {
    message(
      "ssm: failed situation(s): ",
      paste(sprintf("%s (%s)", failed, run$status$message[run$status$status != "ok"]), collapse = "; ")
    )
  }

  sim_list <- list()
  for (sit in setdiff(situation, failed)) {
    d <- run$daily[run$daily$id == sit, , drop = FALSE]
    if (nrow(d) == 0L) next
    date <- ssm_dates(d)
    sim <- data.frame(Date = date, stringsAsFactors = FALSE)
    for (v in daily_vars) sim[[v]] <- as.numeric(d[[v]])
    if (length(summary_req)) {
      s <- run$summary[run$summary$id == sit, , drop = FALSE]
      key <- paste0(s$sheet, "!", s$cell)
      for (v in summary_req) {
        value <- suppressWarnings(as.numeric(s$value[match(model_options$summary_vars[[v]], key)]))
        sim[[v]] <- rep(value, nrow(sim))
      }
    }
    sim <- ssm_extend(sim, model_options$extend_dates[[sit]])
    if (!is.null(dates)) sim <- sim[sim$Date %in% dates, , drop = FALSE]
    sim_list[[sit]] <- sim
  }
  attr(sim_list, "class") <- "cropr_simulation"
  list(sim_list = sim_list, error = length(failed) > 0L)
}

# Calendar dates of the daily rows. SSM writes the calendar year (Yr/Year);
# SSM-iCrop2 writes the sowing year (Pyear), so the dates are counted from the
# first row with the day counter DAP, which also handles the change of year.
ssm_dates <- function(d) {
  year_col <- intersect(c("Yr", "Year"), names(d))
  if (length(year_col)) {
    return(as.POSIXct(sprintf("%04d-%03d", as.integer(d[[year_col[1]]]), as.integer(d$DOY)),
      format = "%Y-%j", tz = "UTC"
    ))
  }
  if (all(c("Pyear", "DOY", "DAP") %in% names(d))) {
    first <- as.POSIXct(sprintf("%04d-%03d", as.integer(d$Pyear[1]), as.integer(d$DOY[1])),
      format = "%Y-%j", tz = "UTC"
    )
    return(first + (as.integer(d$DAP) - as.integer(d$DAP[1])) * 86400)
  }
  stop("cannot build dates: the daily table needs Yr/Year and DOY, or Pyear, DOY and DAP")
}

# Appends rows for dates after the last simulated day, with its values.
ssm_extend <- function(sim, dates) {
  if (is.null(dates) || nrow(sim) == 0L) {
    return(sim)
  }
  extra <- sort(unique(dates[dates > max(sim$Date)]))
  if (length(extra) == 0L) {
    return(sim)
  }
  last <- sim[rep(nrow(sim), length(extra)), , drop = FALSE]
  last$Date <- extra
  out <- rbind(sim, last)
  rownames(out) <- NULL
  out
}

# ---------------------------------------------------------------------------
# Observations (long CSV format <-> CroptimizR obs_list)

#' Reads observations in long format.
#'
#' Columns: `situation`, `date` (YYYY-MM-DD), `variable`, `value`; optional
#' `site`, `year`, `unit`, `sd`, `comment`. Variables are daily variables of
#' the model (LAI, WTOP, WGRN...) or summary variables (DTMAT...). Returns the
#' CroptimizR obs_list: one data.frame per situation, a POSIXct Date column
#' and one column per variable.
ssm_read_obs <- function(file, situations = NULL) {
  obs <- utils::read.csv(file, stringsAsFactors = FALSE, check.names = FALSE, na.strings = c("", "NA"))
  required <- c("situation", "date", "variable", "value")
  missing <- setdiff(required, names(obs))
  if (length(missing)) stop("observations: missing column(s) ", paste(missing, collapse = ", "))
  obs <- obs[!is.na(obs$value), , drop = FALSE]
  obs$Date <- as.POSIXct(obs$date, format = "%Y-%m-%d", tz = "UTC")
  if (anyNA(obs$Date)) {
    stop(
      "observations: invalid dates (expected YYYY-MM-DD): ",
      paste(unique(obs$date[is.na(obs$Date)]), collapse = ", ")
    )
  }
  if (!is.null(situations)) {
    unknown <- setdiff(unique(obs$situation), situations$situation)
    if (length(unknown)) stop("observations: unknown situation(s) ", paste(unknown, collapse = ", "))
  }
  dup <- duplicated(obs[c("situation", "Date", "variable")])
  if (any(dup)) {
    stop(
      "observations: several values for the same situation, date and variable (",
      nrow(obs[dup, ]), " rows)"
    )
  }
  lapply(split(obs, obs$situation), function(x) {
    wide <- stats::reshape(x[c("Date", "variable", "value")],
      idvar = "Date", timevar = "variable",
      direction = "wide"
    )
    names(wide) <- sub("^value\\.", "", names(wide))
    wide <- wide[order(wide$Date), , drop = FALSE]
    rownames(wide) <- NULL
    wide
  })
}

#' Writes an obs_list (or sim_list) in the long observation format.
ssm_write_obs <- function(obs_list, file, situations = NULL, units = NULL) {
  rows <- do.call(rbind, lapply(names(obs_list), function(sit) {
    x <- obs_list[[sit]]
    vars <- setdiff(names(x), "Date")
    do.call(rbind, lapply(vars, function(v) {
      keep <- !is.na(x[[v]])
      if (!any(keep)) {
        return(NULL)
      }
      data.frame(
        situation = sit, date = format(x$Date[keep], "%Y-%m-%d"), variable = v,
        value = signif(x[[v]][keep], 6), stringsAsFactors = FALSE
      )
    }))
  }))
  if (!is.null(situations)) {
    i <- match(rows$situation, situations$situation)
    rows <- cbind(rows["situation"],
      site = if ("site" %in% names(situations)) situations$site[i] else NA,
      year = if ("year" %in% names(situations)) situations$year[i] else NA,
      rows[c("date", "variable", "value")]
    )
  }
  if (!is.null(units)) rows$unit <- unname(units[rows$variable])
  rows <- rows[order(rows$situation, rows$variable, rows$date), , drop = FALSE]
  utils::write.csv(rows, file, row.names = FALSE, na = "")
  invisible(rows)
}

# Units of the main SSM variables (for templates and plots).
ssm_units <- c(
  LAI = "m2/m2", WLF = "g/m2", WST = "g/m2", WVEG = "g/m2", WGRN = "g/m2", WTOP = "g/m2",
  DDMP = "g/m2/d", CTU = "degC.d", DEPORT = "mm", ATSWRZ = "mm", FTSWRZ = "-",
  NLF = "g N/m2", NST = "g N/m2", NVEG = "g N/m2", NGRN = "g N/m2", CNUP = "g N/m2",
  DTEMR = "days after sowing", DTTLM = "days after sowing", DTBSG = "days after sowing",
  DTTSG = "days after sowing", DTMAT = "days after sowing"
)
