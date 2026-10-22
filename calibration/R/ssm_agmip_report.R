# Restore and display CroptimizR's original reports, without recalibration.
if (.Platform$OS.type == "windows") invisible(Sys.setlocale("LC_CTYPE", ".UTF-8"))

ssm_report_html_table <- function(d) {
  esc <- function(x) {
    x <- as.character(x); x[is.na(x)] <- ""
    x <- gsub("&", "&amp;", x, fixed=TRUE)
    x <- gsub("<", "&lt;", x, fixed=TRUE)
    gsub(">", "&gt;", x, fixed=TRUE)
  }
  if (!is.data.frame(d)) d <- as.data.frame(d)
  paste0("<table><thead><tr>",paste0("<th>",esc(names(d)),"</th>",collapse=""),
    "</tr></thead><tbody>",paste(vapply(seq_len(nrow(d)),function(i) {
      paste0("<tr>",paste0("<td>",esc(unlist(d[i,,drop=FALSE])),"</td>",collapse=""),"</tr>")
    },""),collapse=""),"</tbody></table>")
}

ssm_export_agmip_report <- function(results_dir, export_dir=NULL,
                                   html_file=file.path(results_dir,"report.html")) {
  if (!requireNamespace("pdftools",quietly=TRUE)) stop("Install pdftools to render the protocol figures.")
  result <- readRDS(file.path(results_dir,"agmip_result.rds"))
  graphics <- readRDS(file.path(results_dir,"protocol_graphics.rds"))
  csv <- readRDS(file.path(results_dir,"protocol_csv_reports.rds"))
  config_file <- file.path(results_dir,"configuration.rds")
  config <- if(file.exists(config_file)) readRDS(config_file) else NULL
  label <- if(isTRUE(config$smoke_test)) "TEST COURT — résultats non convergés" else "Calibration enregistrée — réglages de la configuration sauvegardée"
  # CSV/PDF writes are refused in this workspace. Use the persistent system
  # temporary directory, not R's session tempdir(), which is deleted on exit.
  if(is.null(export_dir)) export_dir <- file.path(Sys.getenv("TEMP",tempdir()),"SSM_AgMIP_reports",basename(normalizePath(results_dir)))
  dir.create(export_dir,recursive=TRUE,showWarnings=FALSE)
  stage_names <- c("Default","Step6.phenology","Step6.leaf_area","Step6.biomass","Step7","Diagnostics")
  titles <- c("Valeurs par défaut","Étape 6 — phenology","Étape 6 — leaf_area","Étape 6 — biomass","Étape 7 — estimation conjointe","Diagnostics du protocole")
  sections <- setNames(lapply(titles,function(title) list(title=title,tables=list(),figures=list())),stage_names)
  classify <- function(name) {
    if(grepl("default",name,ignore.case=TRUE)) return("Default")
    for(s in stage_names[2:4]) if(grepl(s,name,fixed=TRUE)) return(s)
    if(grepl("step7",name,ignore.case=TRUE)) return("Step7")
    "Diagnostics"
  }
  safe_path <- function(name) {
    if(grepl("(^[/\\\\]|^[A-Za-z]:|(^|[/\\\\])\\.\\.([/\\\\]|$))",name)) stop("Unsafe archived report path")
    p <- file.path(export_dir,name);dir.create(dirname(p),recursive=TRUE,showWarnings=FALSE);p
  }
  stats <- result$stats_per_step
  if(is.data.frame(stats) && "step" %in% names(stats)) {
    for(stage in stage_names) {
      # Use original protocol statistics, not statistics recalculated by us.
      selected <- vapply(as.character(stats$step),classify,"")==stage
      if(any(selected)) sections[[stage]]$tables[["Statistiques CroptimizR (échelle utilisée par le protocole)"]] <- stats[selected,,drop=FALSE]
    }
  }
  for(name in names(csv)) {
    path <- safe_path(name)
    writeLines(csv[[name]],path,useBytes=TRUE)
    sep <- if(grepl(";",csv[[name]][1],fixed=TRUE)) ";" else ","
    table <- utils::read.table(text=paste(csv[[name]],collapse="\n"),header=TRUE,sep=sep,
      quote="\"",check.names=FALSE,stringsAsFactors=FALSE,comment.char="",fill=TRUE)
    stage <- classify(name)
    sections[[stage]]$tables[[paste("Rapport original :",basename(name))]] <- table
  }
  sections$Step7$tables[["Valeurs par défaut, après étape 6 et après étape 7"]] <- result$values_per_step
  sections$Step7$tables[["Poids de l'étape 7"]] <- result$step7$weights
  sections$Step7$tables[["Coût de l'étape 7"]] <- data.frame(
    evaluations=result$step7$total_eval_count,seconds=result$step7$total_time)
  for(name in names(graphics)) {
    path <- safe_path(name);writeBin(graphics[[name]],path)
    if(grepl("\\.pdf$",name,ignore.case=TRUE)) {
      pages <- pdftools::pdf_info(path)$pages
      pattern <- paste0(sub("\\.pdf$","",path,ignore.case=TRUE),"_page_%03d.%s")
      files <- suppressMessages(pdftools::pdf_convert(path,format="png",dpi=100,filenames=pattern,verbose=FALSE))
      stopifnot(length(files)==pages, !anyDuplicated(files))
    } else files <- path
    stage <- classify(name)
    for(i in seq_along(files)) {
      sections[[stage]]$figures[[length(sections[[stage]]$figures)+1L]] <- list(
        title=paste(name,"— page",i),file=files[i],
        png=readBin(files[i],"raw",n=file.info(files[i])$size))
    }
  }
  report <- list(label=label,results_dir=normalizePath(results_dir),export_dir=normalizePath(export_dir),sections=sections)
  html <- c('<!doctype html><html lang="fr"><meta charset="utf-8"><title>Résultats AgMIP</title>',
    '<style>body{font-family:Arial;margin:30px}table{border-collapse:collapse;font-size:13px}td,th{border:1px solid #ccc;padding:6px}th{background:#eee}img{max-width:100%;height:auto}h2{margin-top:50px}</style>',
    paste0("<h1>Résultats automatiques CroptimizR / AgMIP</h1><p>",label,"</p>"),
    '<p>Les statistiques du protocole portent sur ses variables transformées (log1p pour LAI, WTOP et WGRN). Les PDF originaux et CSV sont exportés dans les sous-dossiers de ce rapport.</p>')
  for(section in sections) {
    html <- c(html,paste0("<h2>",section$title,"</h2>"))
    for(name in names(section$tables)) html <- c(html,paste0("<h3>",name,"</h3>"),ssm_report_html_table(section$tables[[name]]))
    for(fig in section$figures) html <- c(html,paste0("<h3>",fig$title,"</h3><img src=\"data:image/png;base64,",jsonlite::base64_enc(fig$png),"\">"))
  }
  prepared_html <- file.path(export_dir,"report.html")
  writeLines(enc2utf8(c(html,"</html>")),prepared_html,useBytes=TRUE)
  # The self-contained HTML belongs with the workspace results. Its embedded
  # PNG images do not depend on the temporary PDF/PNG export directory.
  dir.create(dirname(html_file),recursive=TRUE,showWarnings=FALSE)
  destination <- normalizePath(html_file,mustWork=FALSE)
  if(normalizePath(prepared_html,mustWork=FALSE)!=destination) {
    copied <- suppressWarnings(file.copy(prepared_html,html_file,overwrite=TRUE))
    if(!copied) stop("Windows refused the workspace HTML destination: ",destination,
      ". The completed report is ready at ",normalizePath(prepared_html),
      ". Copy it using Windows Explorer or resolve the write restriction, then retry.")
  }
  report$html_file <- normalizePath(html_file,mustWork=FALSE)
  report
}

ssm_agmip_report_outputs <- function(report,stage) {
  section <- report$sections[[stage]]
  if(is.null(section)) stop("Unknown report stage: ",stage)
  outputs <- list(list(output_type="display_data",metadata=setNames(list(),character()),
    data=list("text/html"=paste0("<h2>",section$title,"</h2><p>",report$label,"</p>"))))
  for(name in names(section$tables)) outputs[[length(outputs)+1L]] <- list(
    output_type="display_data",metadata=setNames(list(),character()),
    data=list("text/html"=paste0("<h3>",name,"</h3>",ssm_report_html_table(section$tables[[name]]))))
  for(fig in section$figures) {
    outputs[[length(outputs)+1L]] <- list(output_type="display_data",metadata=setNames(list(),character()),
      data=list("text/html"=paste0("<p>",fig$title,"</p>")))
    outputs[[length(outputs)+1L]] <- list(output_type="display_data",metadata=setNames(list(),character()),
      data=list("image/png"=jsonlite::base64_enc(fig$png),"text/plain"=fig$title))
  }
  outputs
}

ssm_show_agmip_report <- function(report,stage) {
  if(!requireNamespace("IRdisplay",quietly=TRUE)) stop("IRdisplay required to show results in a notebook.")
  for(o in ssm_agmip_report_outputs(report,stage)) {
    if(!is.null(o$data[["text/html"]])) IRdisplay::display_html(o$data[["text/html"]])
    else IRdisplay::display_png(data=jsonlite::base64_dec(o$data[["image/png"]]))
  }
  invisible(NULL)
}
