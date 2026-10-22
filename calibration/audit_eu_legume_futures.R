# Read-only audit of EU Legume Futures; does not prepare or run simulations.
# Run from the SSM root: Rscript --vanilla calibration/audit_eu_legume_futures.R
# Windows rejects the inherited Unix locale C.UTF-8 on this machine. Set
# a supported UTF-8 character locale before parsing non-ASCII report text.
if (.Platform$OS.type == "windows") {
  if (!nzchar(Sys.setlocale("LC_CTYPE", ".UTF-8"))) stop("UTF-8 locale unavailable")
}
suppressPackageStartupMessages(library(readxl))
source_root <- Sys.getenv("EU_LEGUME_SOURCE", "D:/Mes Donnees/EU_Legume_Futures")
output_root <- "calibration/data/eu_legume_futures_inventory"
dir.create(output_root, recursive = TRUE, showWarnings = FALSE)
issues <- list()
raw_sheets <- list()
add_issue <- function(code, severity, file = "", sheet = "", row = NA_integer_,
                      situation = "", detail = "") {
  issues[[length(issues) + 1L]] <<- data.frame(code, severity, file, sheet,
    source_row = row, situation, detail, stringsAsFactors = FALSE)
}
num <- function(x) suppressWarnings(as.numeric(gsub(",", ".", trimws(as.character(x)), fixed = TRUE)))
nonempty <- function(x) !is.na(x) & nzchar(trimws(as.character(x)))
parse_date <- function(x) {
  x <- trimws(as.character(x))
  out <- as.Date(rep(NA_character_, length(x)))
  serial <- num(x)
  use <- !is.na(serial) & serial > 10000 & serial < 100000
  out[use] <- as.Date(serial[use], origin = "1899-12-30")
  for (fmt in c("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%Y/%m/%d", "%d-%m-%Y")) {
    use <- is.na(out) & nonempty(x)
    out[use] <- suppressWarnings(as.Date(x[use], format = fmt))
  }
  out
}
read_sheet <- function(file, sheet) {
  warnings <- character()
  out <- withCallingHandlers(read_excel(file, sheet = sheet, col_types = "text",
    .name_repair = "minimal"), warning = function(w) {
      warnings <<- c(warnings, conditionMessage(w)); invokeRestart("muffleWarning")
    })
  if (length(warnings)) add_issue("excel_read_warning", "review", basename(file), sheet,
                                 detail = paste(unique(warnings), collapse = "; "))
  out <- as.data.frame(out, check.names = FALSE, stringsAsFactors = FALSE)
  raw_sheets[[paste(basename(file),sheet,sep="::")]] <<- out
  out
}
field <- function(d, name) {
  i <- match(name, names(d))
  if (is.na(i)) rep(NA_character_, nrow(d)) else as.character(d[[i]])
}
bind <- function(x) if (length(x)) do.call(rbind, x) else data.frame()

# Explicit crosswalk: candidates are not silently treated as validated mappings.
mapping <- data.frame(
  observed = c("AGB", "Root", "Grain yield", "LAI", "Plant height", "GNC", "AGBNC",
               "BBCH 09 / emergence", "BBCH 61 / R1-first flowering", "BBCH 89", "Soybean R7-maturity",
               "Other phenological stages"),
  ssm_variable = c("WTOP", NA, "WGRN", "LAI", NA,
    "100*NGRN/WGRN", "100*(NLF+NST+NGRN)/WTOP", "dtEMR",
    "R1.SEL.SIL", "R8.MAT", "R7.PM", NA),
  status = c("unit_conversion", "not_exported", "unit_conversion", "direct", "not_exported",
    "derived_not_implemented", "derived_not_implemented", "date_conversion",
    "stage_validation_required", "stage_validation_required", "stage_validation_required", "unresolved"),
  target_unit = c("g/m2", NA, "g/m2", "m2/m2", NA, "%", "%", "DOY", "DOY", "DOY", "DOY", NA),
  note = c("kg/ha -> g/m2: divide by 10; ensure aboveground dry matter definition",
    "Root biomass is not exported by the current CLI daily table",
    "kg/ha -> g/m2: divide by 10; check dry matter/moisture basis and harvest date",
    "Same unit; actual sampling dates retained",
    "No plant height variable in current DailyO/YearlyO exports",
    "Guard zero grain mass; N simulation must be active; ratio is not yet a wrapper output",
    "Aboveground N / aboveground dry matter; guard zero mass; confirm observation definition",
    "Sowing date + days after sowing -> calendar date -> DOY; handle winter seasons",
    "Legume code bdFLW=bdR1; validate each crop and stage definition; mixed wheat/maize header",
    "Confirm full ripeness vs model harvest maturity; do not substitute physiological maturity",
    "Candidate correspondence to physiological maturity; validate soybean representation",
    "No interpolation or BBCH 65/81 date shift without documented evidence"), stringsAsFactors = FALSE)

inventory <- list(); observations <- list(); operations <- list(); exclusions <- list()
crop_files <- sort(list.files(file.path(source_root, "Crop data"), "\\.xlsx$", full.names = TRUE))
stopifnot(length(crop_files)>0L)
for (file in crop_files) {
  workbook <- sub("\\.xlsx$", "", basename(file))
  cat("Auditing", workbook, "\n")
  general <- read_sheet(file, "General")
  id <- field(general, "Exp ID")
  valid <- nonempty(id) & !is.na(num(id))
  exclusions[[length(exclusions)+1L]] <- data.frame(workbook, sheet="General",
    physical_rows=nrow(general), retained=sum(valid), excluded=sum(!valid))
  rows <- which(valid)
  g <- general[valid, , drop = FALSE]
  ids <- field(g, "Exp ID")
  keys <- paste0(workbook, "__exp_", ids)
  sow <- parse_date(field(g,"Sowing date")); harvest <- parse_date(field(g,"Harvesting date"))
  type <- field(g, "Type")
  calibration_type <- if (workbook == "Soybean") {
    ifelse(type %in% c("0000","000","00"), "Soybean_early_0000_00",
      ifelse(type == "0", "Soybean_medium_0", ifelse(type %in% c("I","II"), "Soybean_late_I_II", NA)))
  } else rep(workbook, nrow(g))
  trial <- data.frame(situation = keys, workbook, source_file = basename(file),
    source_row = rows + 1L, exp_id = ids, detailed_id = field(g,"Detailed_ID"),
    crop = field(g,"Crop"), crop_type = type, calibration_type,
    cultivar = field(g,"Cultivar"), site = field(g,"Site"), country = field(g,"Country"),
    latitude = num(field(g,"Latitude")), season_year = num(field(g,"Year")),
    sowing_raw = field(g,"Sowing date"), sowing_date = sow,
    harvest_raw = field(g,"Harvesting date"), harvest_date = harvest,
    density_raw = field(g,"Density"), density_plants_m2 = num(field(g,"Density")),
    fertilizer_flag = tolower(trimws(field(g,"Fertilization"))),
    irrigation_flag = tolower(trimws(field(g,"Irrigation"))),
    dataset = field(g,"Dataset"), climate_reference = field(g,"Climate file"),
    soil_reference = field(g,"Soil file"),
    declared_LAI=num(field(g,"LAI")),declared_height=num(field(g,"PH")),
    declared_AGB=num(field(g,"AGB")),declared_yield=num(field(g,"GY")),
    declared_N=num(field(g,"NC")),declared_total=num(field(g,"TOT")),
    stringsAsFactors = FALSE)
  inventory[[length(inventory)+1L]] <- trial
  for (i in seq_len(nrow(trial))) {
    flag <- function(code,severity,detail) add_issue(code,severity,basename(file),"General",rows[i]+1L,keys[i],detail)
    if (is.na(sow[i])) flag("sowing_date_missing_or_invalid","blocking",trial$sowing_raw[i])
    if (is.na(harvest[i])) flag("harvest_date_missing_or_invalid","blocking",trial$harvest_raw[i])
    if (!is.na(sow[i]) && !is.na(harvest[i]) && harvest[i] <= sow[i]) flag("harvest_not_after_sowing","blocking",paste(sow[i],harvest[i]))
    if (is.na(trial$density_plants_m2[i]) || trial$density_plants_m2[i] <= 0) flag("density_missing_or_invalid","blocking",trial$density_raw[i])
    if (!trial$dataset[i] %in% c("Calibration","Evaluation")) flag("dataset_invalid","blocking",trial$dataset[i])
    if (is.na(calibration_type[i])) flag("crop_type_unassigned","blocking",type[i])
    if (is.na(trial$latitude[i]) || abs(trial$latitude[i]) > 90) flag("latitude_invalid","blocking",as.character(trial$latitude[i]))
    if (!is.na(harvest[i]) && !is.na(trial$season_year[i]) && as.integer(format(harvest[i],"%Y")) != trial$season_year[i]) flag("year_differs_from_harvest_year","review",paste(trial$season_year[i], harvest[i]))
  }
  for (s in intersect(c("Phenology","Biomass","Yield","Nitrogen","LAI","Height","Management"), excel_sheets(file))) {
    d <- read_sheet(file,s)
    raw_id <- field(d,"Exp ID")
    valid <- nonempty(raw_id) & !is.na(num(raw_id))
    exclusions[[length(exclusions)+1L]] <- data.frame(workbook,sheet=s,
      physical_rows=nrow(d),retained=sum(valid),excluded=sum(!valid))
    rr <- which(valid); d <- d[valid,,drop=FALSE]
    if (!nrow(d)) next
    exp_id <- field(d,"Exp ID"); match_trial <- match(exp_id,ids)
    key <- paste0(workbook,"__exp_",exp_id)
    dates <- parse_date(field(d,"Date"))
    variable <- if(s=="Phenology") field(d,"BBCH") else if(s=="Management") field(d,"Operation") else field(d,"Variable")
    value_raw <- if(s=="Phenology") field(d,"DOY") else if(s=="Management") field(d,"Dose") else field(d,"Value")
    unit <- if(s=="Phenology") rep("DOY",nrow(d)) else if(s=="Management") field(d,"Unit") else field(d,"Unit of measure")
    rec <- data.frame(situation=key,workbook,source_file=basename(file),sheet=s,source_row=rr+1L,
      exp_id, dataset=trial$dataset[match_trial],calibration_type=calibration_type[match_trial],
      date_raw=field(d,"Date"),date=dates,variable_raw=variable,value_raw,
      value=num(value_raw),unit_raw=unit,note_raw=field(d,"Notes"), stringsAsFactors=FALSE)
    if(s=="Management") {
      operations[[length(operations)+1L]] <- rec
    } else {
      rec$ssm_variable <- NA_character_; rec$mapping_status <- "unresolved"
      rec$ssm_unit <- NA_character_; rec$value_ssm_units <- NA_real_
      for(i in seq_len(nrow(rec))) {
        v <- trimws(variable[i]); u <- tolower(gsub("[[:space:]]","",unit[i]))
        if(s=="Phenology") {
          if(v %in% c("9","09","emergence","VE")) m <- 8L
          else if(v %in% c("61","60","R1-first flowering","R1")) m <- 9L
          else if(v=="89") m <- 10L
          else if(v %in% c("R7-maturity","R7")) m <- 11L
          else m <- 12L
          rec$ssm_unit[i] <- "DOY"
          rec$value_ssm_units[i] <- rec$value[i]
        } else {
          m <- match(v,mapping$observed)
          if(!is.na(m)) {
            rec$ssm_unit[i] <- mapping$target_unit[m]
            if(v %in% c("AGB","Grain yield")) {
              factor <- if(!is.na(u) && u %in% c("kg/ha","kgha-1","kg/ha(dm)")) 0.1 else if(!is.na(u) && u %in% c("g/m2","g/m^2","gm-2")) 1 else if(!is.na(u) && u %in% c("t/ha","tha-1")) 100 else NA_real_
              rec$value_ssm_units[i] <- rec$value[i] * factor
            } else if(v=="LAI" && !is.na(u) && u %in% c("m^2/m^2","m2/m2","m²/m²")) rec$value_ssm_units[i] <- rec$value[i]
            else if(v %in% c("GNC","AGBNC") && !is.na(u) && u=="%") rec$value_ssm_units[i] <- rec$value[i]
          }
        }
        if(!is.na(m)) {rec$ssm_variable[i] <- mapping$ssm_variable[m];rec$mapping_status[i] <- mapping$status[m]}
      }
      observations[[length(observations)+1L]] <- rec
    }
    for(i in seq_len(nrow(rec))) {
      flag <- function(code,severity,detail) add_issue(code,severity,basename(file),s,rr[i]+1L,key[i],detail)
      j <- match_trial[i]
      if(is.na(j)) {flag("orphan_experiment_reference","blocking",exp_id[i]);next}
      if(is.na(dates[i])) flag(if(s=="Management") "event_date_missing_or_invalid" else "observation_date_missing_or_invalid","blocking",rec$date_raw[i])
      if(is.na(rec$value[i]) || !is.finite(rec$value[i])) flag(if(s=="Management") "event_dose_missing_or_nonnumeric" else "value_missing_or_nonnumeric",if(s=="Management") "blocking" else "review",value_raw[i])
      if(!is.na(rec$value[i]) && rec$value[i]<0) flag("negative_value","review",paste(variable[i],value_raw[i]))
      if(!is.na(dates[i]) && !is.na(sow[j]) && dates[i]<sow[j]) flag("date_before_sowing","review",paste(variable[i],dates[i],"sowing",sow[j]))
      if(!is.na(dates[i]) && !is.na(harvest[j]) && dates[i]>harvest[j]) flag("date_after_harvest","review",paste(variable[i],dates[i],"harvest",harvest[j]))
      if(s %in% c("Biomass","Yield") && !is.na(dates[i]) && !is.na(sow[j]) && dates[i]==sow[j] && !is.na(rec$value[i]) && rec$value[i]>0) flag("positive_biomass_or_yield_on_sowing_date","review",paste(variable[i],rec$value[i],unit[i]))
      if(s=="Phenology" && !is.na(dates[i]) && !is.na(rec$value[i]) && rec$value[i] != as.integer(format(dates[i],"%j"))) flag("doy_date_disagreement","review",paste("stored",rec$value[i],"calendar",format(dates[i],"%j")))
      if(s!="Management" && s!="Phenology" && rec$mapping_status[i] %in% c("direct","unit_conversion","derived_not_implemented") && is.na(rec$value_ssm_units[i]) && !is.na(rec$value[i])) flag("unit_conversion_unresolved","review",paste(variable[i],unit[i]))
      if(s!="Management" && rec$mapping_status[i]=="unresolved") flag("variable_mapping_unresolved","review",variable[i])
    }
  }
}
trials <- bind(inventory); obs <- bind(observations); management <- bind(operations)
excluded <- bind(exclusions)
stopifnot(!anyDuplicated(trials$situation))
for (set in c("Calibration","Evaluation")) stopifnot(any(trials$dataset==set))
count_checks <- list()
for(i in seq_len(nrow(trials))) {
  d <- obs[obs$situation==trials$situation[i],]
  measured <- c(LAI=sum(d$sheet=="LAI" & d$variable_raw=="LAI",na.rm=TRUE),
    height=sum(d$sheet=="Height",na.rm=TRUE),AGB=sum(d$sheet=="Biomass" & d$variable_raw=="AGB",na.rm=TRUE),
    yield=sum(d$sheet=="Yield",na.rm=TRUE),N=sum(d$sheet=="Nitrogen",na.rm=TRUE),
    total=sum(d$sheet!="Phenology",na.rm=TRUE))
  for(group in names(measured)) {
    declared <- trials[[paste0("declared_",group)]][i]
    # Blank declarations are retained as unknown, not silently interpreted as 0.
    status <- if(is.na(declared)) "not_declared" else if(declared==measured[[group]]) "equal" else "different"
    count_checks[[length(count_checks)+1L]] <- data.frame(situation=trials$situation[i],
      group,declared,observed=unname(measured[[group]]),status,stringsAsFactors=FALSE)
    if(status=="different") add_issue("declared_count_differs_from_records","review",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],paste(group,"declared",declared,"records",measured[[group]],"definitions to verify"))
  }
}
declared_count_checks <- bind(count_checks)
for(s in trials$situation) {
  d <- obs[obs$situation==s & obs$sheet=="Phenology",]
  dates <- lapply(c("dtEMR","R1.SEL.SIL","R7.PM","R8.MAT"),function(v) d$date[!is.na(d$ssm_variable) & d$ssm_variable==v & !is.na(d$date)])
  pairs <- list(c(1L,2L),c(2L,3L),c(2L,4L))
  for(pair in pairs) if(length(dates[[pair[1]]]) && length(dates[[pair[2]]]) && max(dates[[pair[1]]])>min(dates[[pair[2]]])) {
    add_issue("phenology_stage_order_conflict","review",d$source_file[1],"Phenology",situation=s,
      detail="Candidate stage dates not in biological order; inspect repeats and stage semantics")
  }
}

# Duplicate records are retained; different measured values may be replicates.
for(d in list(obs,management)) {
  key <- paste(d$situation,d$sheet,d$date,d$variable_raw,sep="|")
  duplicates <- duplicated(key) | duplicated(key,fromLast=TRUE)
  for(i in which(duplicates)) add_issue("repeated_date_variable_record","review",d$source_file[i],d$sheet[i],d$source_row[i],d$situation[i],paste(d$variable_raw[i],d$date[i],d$value_raw[i]))
}
split_key <- paste(trials$calibration_type,trials$site,trials$season_year,trials$cultivar,sep="|")
for(k in unique(split_key)) {
  ix <- which(split_key==k)
  if(length(unique(trials$dataset[ix]))>1L) for(i in ix) add_issue("calibration_evaluation_unit_overlap","review",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],k)
}

# Audit every supplied climate and soil CSV; keep exact references distinct
# from possible aliases. No fuzzy match is automatically accepted.
normalize_name <- function(x) {
  x <- tolower(iconv(basename(x),to="ASCII//TRANSLIT"))
  x <- sub("\\.csv$","",x)
  x <- sub("^(climate|soil|site)[_ -]*","",x)
  gsub("[^a-z0-9]","",x)
}
files_list <- list()
for(kind in c("climate","soil")) {
  folder <- if(kind=="climate") "Climate data" else "Soil data"
  paths <- sort(list.files(file.path(source_root,"Soil and climate data",folder),"\\.csv$",full.names=TRUE))
  for(path in paths) {
    if(match(path,paths) %% 25L == 1L) cat("Auditing",kind,"files:",match(path,paths),"/",length(paths),"\n")
    first <- readLines(path,n=2L,warn=FALSE)
    separators <- c(",",";","\t")
    delimiter <- separators[which.max(vapply(separators,function(s) length(strsplit(first[1],s,fixed=TRUE)[[1]]),integer(1)))]
    header_raw <- scan(text=sub("^\ufeff","",first[1]),what=character(),sep=delimiter,quote="\"",quiet=TRUE)
    header <- tolower(trimws(header_raw))
    aliases <- c(date="iso-date",tempmin="tmin",tempmean="tavg",tempmax="tmax",
      precipitation="precip",radiation="globrad",windspeed="wind",relhumcalc="relhumid",
      soilorganiccarbon="soil_organic_carbon",soilbulkdensity="bulk_density")
    renamed <- match(header,names(aliases))
    header[!is.na(renamed)] <- unname(aliases[renamed[!is.na(renamed)]])
    second <- scan(text=first[2],what=character(),sep=delimiter,quote="\"",quiet=TRUE)
    has_units_row <- if(kind=="climate") is.na(parse_date(second[1])) else is.na(num(second[1]))
    skip_rows <- if(has_units_row) 2L else 1L
    problem <- character()
    file_warnings <- character()
    d <- tryCatch(withCallingHandlers(read.table(path,header=FALSE,skip=skip_rows,sep=delimiter,quote="\"",fill=TRUE,
      col.names=make.unique(header),colClasses="character",comment.char="",stringsAsFactors=FALSE),
      warning=function(w) {file_warnings <<- c(file_warnings,conditionMessage(w));invokeRestart("muffleWarning")}),
      error=function(e) {problem <<- conditionMessage(e);NULL})
    n <- if(is.null(d)) 0L else nrow(d)
    date_min <- date_max <- as.Date(NA); gaps <- duplicate_dates <- bad_dates <- missing_values <- 0L
    invalid_physical <- 0L
    if(!is.null(d) && kind=="climate") {
      date_col <- if("iso-date" %in% names(d)) "iso-date" else names(d)[1]
      date <- parse_date(d[[date_col]])
      bad_dates <- sum(is.na(date))
      if(any(!is.na(date))) {
        date_min <- min(date,na.rm=TRUE);date_max <- max(date,na.rm=TRUE)
        duplicate_dates <- sum(duplicated(date[!is.na(date)]))
        gaps <- length(setdiff(seq(date_min,date_max,by="day"),date[!is.na(date)]))
      }
      required <- c("tmin","tmax","precip","globrad")
      absent <- setdiff(required,names(d))
      if(length(absent)) problem <- c(problem,paste("missing columns",paste(absent,collapse=",")))
      for(v in intersect(required,names(d))) missing_values <- missing_values + sum(!is.finite(num(d[[v]])))
      if(all(c("tmin","tmax") %in% names(d))) invalid_physical <- invalid_physical + sum(num(d$tmin)>num(d$tmax),na.rm=TRUE)
      for(v in intersect(c("precip","globrad"),names(d))) invalid_physical <- invalid_physical + sum(num(d[[v]])<0,na.rm=TRUE)
    } else if(!is.null(d)) {
      required <- c("layer","thickness","bulk_density","soil_organic_carbon","ph","sand","clay","silt")
      absent <- setdiff(required,names(d))
      if(length(absent)) problem <- c(problem,paste("missing columns",paste(absent,collapse=",")))
      for(v in intersect(required,names(d))) missing_values <- missing_values + sum(!is.finite(num(d[[v]])))
      if(all(c("sand","clay","silt") %in% names(d))) {
        texture <- cbind(num(d$sand),num(d$clay),num(d$silt))
        invalid_physical <- sum(rowSums(texture,na.rm=FALSE)>1.02 | rowSums(texture,na.rm=FALSE)<0.98 | apply(texture,1,function(x) any(x<0 | x>1)),na.rm=TRUE)
      }
      for(v in intersect(c("thickness","bulk_density"),names(d))) invalid_physical <- invalid_physical + sum(num(d[[v]])<=0,na.rm=TRUE)
    }
    files_list[[length(files_list)+1L]] <- data.frame(kind,name=basename(path),path,
      bytes=file.info(path)$size,md5=unname(tools::md5sum(path)),delimiter,rows=n,
      header=paste(header_raw,collapse=" | "),canonical_header=paste(header,collapse=" | "),
      has_units_row,units=if(has_units_row) first[2] else NA_character_,
      date_min,date_max,date_gaps=gaps,duplicate_dates,bad_dates,missing_values,
      invalid_physical,parse_problem=paste(problem,collapse="; "),read_warnings=paste(unique(file_warnings),collapse="; "),stringsAsFactors=FALSE)
    for(code in c("date_gaps","duplicate_dates","bad_dates","missing_values","invalid_physical")) {
      value <- get(switch(code,date_gaps="gaps",code))
      if(value>0) add_issue(paste0(kind,"_",code),"review",basename(path),detail=as.character(value))
    }
    if(length(problem)) add_issue(paste0(kind,"_parse_or_schema_problem"),if(is.null(d)) "blocking" else "review",basename(path),detail=paste(problem,collapse="; "))
    if(kind=="climate" && !has_units_row) add_issue("climate_units_not_explicit","review",basename(path),detail="No units row. Confirm source units, especially Radiation; no radiation scaling assumed.")
  }
}
file_inventory <- bind(files_list)
references <- list()
for(i in seq_len(nrow(trials))) for(kind in c("climate","soil")) {
  ref <- trials[[paste0(kind,"_reference")]][i]
  available <- file_inventory[file_inventory$kind==kind,]
  exact <- if(nonempty(ref)) which(tolower(available$name)==tolower(basename(ref))) else integer()
  ext <- if(nonempty(ref)) which(tolower(available$name)==tolower(paste0(basename(ref),".csv"))) else integer()
  candidates <- if(nonempty(ref)) which(normalize_name(available$name)==normalize_name(ref)) else integer()
  match_i <- if(length(exact)==1) exact else if(length(ext)==1) ext else integer()
  status <- if(!nonempty(ref)) "reference_missing" else if(length(exact)==1) "exact" else if(length(ext)==1) "extension_only" else if(length(candidates)) "alias_candidate_unconfirmed" else "not_found"
  matched <- if(length(match_i)) available$name[match_i] else NA_character_
  references[[length(references)+1L]] <- data.frame(situation=trials$situation[i],workbook=trials$workbook[i],kind,
    reference=ref,status,matched_file=matched,candidates=paste(available$name[candidates],collapse="; "),stringsAsFactors=FALSE)
  if(!status %in% c("exact","extension_only")) add_issue(paste0(kind,"_",status),"blocking",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],paste("reference:",ref,"candidates:",paste(available$name[candidates],collapse=", ")))
  if(status=="extension_only") add_issue(paste0(kind,"_reference_extension_missing"),"review",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],paste(ref,"->",matched))
  if(kind=="climate" && length(match_i)) {
    weather <- available[match_i,]
    if(!is.na(trials$sowing_date[i]) && !is.na(trials$harvest_date[i]) &&
       (is.na(weather$date_min) || weather$date_min>trials$sowing_date[i] || weather$date_max<trials$harvest_date[i])) {
      add_issue("climate_season_not_covered","blocking",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],paste(matched,weather$date_min,weather$date_max,"season",trials$sowing_date[i],trials$harvest_date[i]))
    }
  }
}
file_references <- bind(references)
unresolved_references <- file_references[!file_references$status %in% c("exact","extension_only"),]
unresolved_references$reference[is.na(unresolved_references$reference)] <- "<missing>"
unresolved_references <- aggregate(list(experiments=rep(1L,nrow(unresolved_references))),
  unresolved_references[c("workbook","kind","reference","status","candidates")],sum)
file_inventory$experiment_reference_count <- vapply(seq_len(nrow(file_inventory)),function(i) {
  sum(file_references$kind==file_inventory$kind[i] & !is.na(file_references$matched_file) &
        file_references$matched_file==file_inventory$name[i])
},integer(1))

# Positive yes/no flags cannot substitute for dated doses.
for(i in seq_len(nrow(trials))) for(operation in c("Fertilization","Irrigation")) {
  flag <- trials[[if(operation=="Fertilization") "fertilizer_flag" else "irrigation_flag"]][i]
  events <- management[management$situation==trials$situation[i] & tolower(management$variable_raw)==tolower(operation),,drop=FALSE]
  if(!is.na(flag) && flag=="yes" && !nrow(events)) add_issue("management_yes_without_events","blocking",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],operation)
  if(!is.na(flag) && flag=="no" && nrow(events)) add_issue("management_no_with_events","review",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],operation)
  if(is.na(flag) || !flag %in% c("yes","no")) add_issue("management_flag_unknown","review",trials$source_file[i],"General",trials$source_row[i],trials$situation[i],operation)
}
add_issue("soil_hydraulics_and_initial_conditions_unassigned","blocking",detail="Texture profiles are not SSM inputs: SAT, DUL, LL, initial water, drainage, initial NO3/NH4 and other inputs need documented sources or pedotransfer choices; nothing inferred by this audit.")
add_issue("crop_parameterisation_not_validated","blocking",detail="A common legume code branch is not a validated parameter set for every species/type. Winter responses and soybean maturity clusters require expertise tables T0-T3.")
add_issue("phenology_stage_semantics_pending","review",detail="Validate BBCH/soybean stages vs SSM R1/R7/R8, then convert durations to DOY using actual calendar years. No stage shifting performed.")
add_issue("phenology_note_provenance_missing","review",detail="Procedure mentions a Note column for interpolated/shifted stages; current Phenology sheets have no named Note column. Side legends must not be assigned as observation provenance.")
add_issue("limited_group_rule_inconsistent","review",detail="PDF page 2 says limited data are checks, not for fitting; later PDF/Word allow majors and at most one candidate. Obtain a project decision before fitting limited groups.")
add_issue("protocol_settings_differ_from_demo","review",detail="Real-data project uses phenology -> ln(AGB) -> LAI -> height -> plant N -> yield, DOY, type-level parameters, prescribed multi-start and diagnostics T0-T11. Do not reuse demo settings unchanged.")
issue_table <- bind(issues)
obs$basic_date_value_complete <- !is.na(obs$date) & is.finite(obs$value)
obs$record_issue_codes <- vapply(seq_len(nrow(obs)),function(i) {
  paste(unique(issue_table$code[issue_table$file==obs$source_file[i] &
    issue_table$sheet==obs$sheet[i] & !is.na(issue_table$source_row) &
    issue_table$source_row==obs$source_row[i]]),collapse="; ")
},character(1))
trials$blocking_issue_count <- vapply(trials$situation,function(s) sum(issue_table$situation==s & issue_table$severity=="blocking"),integer(1))
trials$review_issue_count <- vapply(trials$situation,function(s) sum(issue_table$situation==s & issue_table$severity=="review"),integer(1))
trials$input_audit_status <- ifelse(trials$blocking_issue_count>0,"blocking_input_issues","expert_review_still_required")
trials$simulation_ready <- FALSE
summary <- bind(lapply(unique(trials$workbook),function(w) {
  t <- trials[trials$workbook==w,]; o <- obs[obs$workbook==w,]
  data.frame(workbook=w,experiments=nrow(t),calibration=sum(t$dataset=="Calibration"),evaluation=sum(t$dataset=="Evaluation"),
    obs_records=nrow(o),dated_numeric_records=sum(o$basic_date_value_complete),management_events=sum(management$workbook==w),
    blocking_trials=sum(t$blocking_issue_count>0),review_trials=sum(t$review_issue_count>0),stringsAsFactors=FALSE)
}))
counts <- aggregate(list(n=rep(1L,nrow(obs))),obs[c("workbook","dataset","sheet","variable_raw","mapping_status")],sum)
count_groups <- bind(lapply(split(obs,paste(obs$workbook,obs$dataset,obs$sheet,sep="|")),function(d) {
  data.frame(workbook=d$workbook[1],dataset=d$dataset[1],sheet=d$sheet[1],records=nrow(d),experiments=length(unique(d$situation)))
}))
save_table <- function(name,value) saveRDS(value,file.path(output_root,paste0(name,".rds")))
save_table("situations_inventory",trials);save_table("observations_inventory",obs)
save_table("management_inventory",management);save_table("issues",issue_table)
save_table("file_inventory",file_inventory);save_table("file_references",file_references)
save_table("unresolved_file_references",unresolved_references)
save_table("variable_mapping_ssm",mapping);save_table("summary_by_crop",summary)
save_table("observation_counts",counts);save_table("observation_groups",count_groups)
save_table("excluded_sheet_rows",excluded)
save_table("declared_count_checks",declared_count_checks)
save_table("raw_excel_sheets",raw_sheets)
source_files <- list.files(source_root,recursive=TRUE,full.names=TRUE)
save_table("provenance",list(source_root=normalizePath(source_root),generated_at=Sys.time(),
  source_files=data.frame(path=source_files,bytes=file.info(source_files)$size,md5=unname(tools::md5sum(source_files))),
  script="calibration/audit_eu_legume_futures.R",session=sessionInfo(),simulations_run=FALSE))

# A readable notebook with saved Markdown tables; no execution required.
md_table <- function(d) {
  d[] <- lapply(d,function(x) {x <- as.character(x);x[is.na(x)] <- "—";gsub("[|\r\n]"," ",x)})
  paste(c(paste0("| ",paste(names(d),collapse=" | ")," |"),
    paste0("| ",paste(rep("---",ncol(d)),collapse=" | ")," |"),
    apply(d,1,function(x) paste0("| ",paste(x,collapse=" | ")," |"))),collapse="\n")
}
cells <- list()
add_cell <- function(type,text) {
  cell <- list(cell_type=type,id=paste0("audit",length(cells)+1L),metadata=setNames(list(),character()),source=as.list(strsplit(text,"(?<=\n)",perl=TRUE)[[1]]))
  if(type=="code") cell <- c(cell,list(execution_count=NULL,outputs=list()))
  cells[[length(cells)+1L]] <<- cell
}
add_cell("markdown",paste0("# Inventaire contrôlé — EU Legume Futures / SSM\n\n",
  "Audit des sources, sans préparation ni exécution de simulation. Les sources sont conservées intactes. Les fichiers RDS de l'inventaire sont dans `",output_root,"`.\n\n",
  "Identifiant interne : nom du classeur + Exp ID. Les valeurs brutes, lignes Excel et valeurs converties sont conservées séparément. Les lignes sans Exp ID numérique sont exclues des observations, avec décompte traçable ; aucune observation suspecte n'est supprimée. Les cellules des feuilles importées, y compris les colonnes sans titre, sont conservées dans raw_excel_sheets.rds. Les nombres annoncés dans General sont confrontés aux lignes mesurées dans declared_count_checks.rds.\n\n",
  "Les conversions d'unités ne valent pas validation agronomique. Les correspondances de stades et les concentrations dérivées restent à valider/implémenter. Aucun profil sol n'a été transformé en paramètres SSM.\n\n",
  md_table(summary)))
issue_counts <- as.data.frame(table(issue_table$severity,issue_table$code),stringsAsFactors=FALSE)
names(issue_counts) <- c("severity","code","count");issue_counts <- issue_counts[issue_counts$count>0,]
issue_counts <- issue_counts[order(issue_counts$severity,-issue_counts$count),]
add_cell("markdown",paste0("## Contrôles et anomalies\n\n",
  "`blocking` : entrée indispensable absente ou non résolue ; `review` : donnée ou choix à examiner, sans correction automatique. Les totaux par expérience n'incluent pas les blocages globaux (sol, paramètres de culture). Aucune situation n'est déclarée prête à simuler.\n\n",
  md_table(issue_counts)))
ref_counts <- as.data.frame(table(file_references$kind,file_references$status),stringsAsFactors=FALSE)
names(ref_counts)<-c("kind","status","experiment_references");ref_counts<-ref_counts[ref_counts$experiment_references>0,]
add_cell("markdown",paste0("## Fichiers météo et sol\n\n",
  "Inventaire des CSV fournis : séparateurs virgule, point-virgule ou tabulation, schémas, unités, plages de dates, lacunes, doublons et contrôles physiques simples. La ligne d'unités, lorsqu'elle existe, n'est pas une observation. Les noms d'en-tête d'origine et leur correspondance canonique sont conservés. Aucune conversion implicite de Radiation : les unités non explicites sont signalées. Les lacunes sont comptées sur toute la période de chaque fichier ; elles ne sont pas nécessairement dans une saison expérimentale.\n\n",
  "`exact` : nom correspondant, casse ignorée ; `extension_only` : extension .csv omise ; `alias_candidate_unconfirmed` : nom normalisé ressemblant, sans association acceptée ; `not_found` : aucune correspondance. Pas de rapprochement flou automatique.\n\n",md_table(ref_counts)))
add_cell("markdown",paste0("## Correspondances des observations avec SSM\n\n",md_table(mapping)))
add_cell("markdown",paste0("## Liste des références de fichiers non résolues\n\n",
  "Chaque ligne indique le nombre d'expériences concernées dans un lot. Les candidats sont des pistes de vérification, pas des remplacements validés.\n\n",md_table(unresolved_references)))
add_cell("markdown",paste0("## Données à examiner en priorité\n\n",
  "Les observations avant semis, après récolte, à date invalide ou de biomasse/rendement positif au semis sont signalées, pas corrigées. Les doublons date-variable peuvent être des répétitions : aucune moyenne n'a été calculée. Les références manquantes ne sont pas remplacées par la météo ou le sol d'un autre site. Les valeurs météo négatives peuvent être des codes de manque (par exemple -999) : le contrôle physique les signale sans les corriger et sans présumer qu'elles se trouvent dans une saison expérimentale. Un pH absent est une information de profil à examiner, pas une obligation propre au code SSM.\n\n",
  md_table(head(issue_table[issue_table$code %in% c("positive_biomass_or_yield_on_sowing_date","date_before_sowing","date_after_harvest","doy_date_disagreement","repeated_date_variable_record"),c("code","file","sheet","source_row","situation","detail")],25))))
add_cell("markdown",paste0("## Décisions scientifiques encore nécessaires\n\n",
  "- Valider les stades BBCH/soja et la conversion en DOY, en conservant les années des saisons d'hiver.\n",
  "- Définir les paramètres par type de culture (soja : clusters précoce, intermédiaire, tardif), avec sources et bornes T0–T3 ; ne pas confondre cultivar expérimental et jeu de paramètres calibré.\n",
  "- Compléter ou valider les références météo/sol ; choisir et documenter les fonctions de pédotransfert et les conditions initiales.\n",
  "- Résoudre les conduites marquées oui sans dates/doses, et les incohérences temporelles.\n",
  "- Hauteur et biomasse racinaire : aucune sortie disponible dans le CLI actuel ; azote en concentration : variables dérivées à implémenter, pas encore disponibles dans le wrapper.\n",
  "- Arbitrer la règle des groupes à données limitées : le PDF indique à la fois un usage de contrôle et un ajustement restreint. Aucun seuil de sélection n'est appliqué par cet inventaire.\n",
  "- Les notes de transformation des dates annoncées dans la procédure ne sont pas identifiées dans une colonne Note des feuilles Phenology ; les légendes latérales ne sont pas des notes d'observation.\n",
  "- Conserver le découpage Calibration/Evaluation ; examiner les recouvrements signalés à l'échelle type-site-année-cultivar avant tout ajustement."))
add_cell("code",paste0("setwd(\"D:/Mes Donnees/SSM\")\n",
  "inventaire <- \"",output_root,"\"\n",
  "situations <- readRDS(file.path(inventaire, \"situations_inventory.rds\"))\n",
  "observations <- readRDS(file.path(inventaire, \"observations_inventory.rds\"))\n",
  "anomalies <- readRDS(file.path(inventaire, \"issues.rds\"))\n",
  "references <- readRDS(file.path(inventaire, \"file_references.rds\"))\n",
  "# Exemples de consultation ; aucun lancement SSM.\n",
  "subset(anomalies, severity == \"blocking\")\n"))
add_cell("code","# Observations de féverole d'hiver, avec leur ligne source et leur statut.\nsubset(observations, workbook == \"Faba_bean_winter\")[1:10, ]\n")
add_cell("code","# Références non résolues : à vérifier dans les sources, sans correction automatique.\nunique(subset(references, status %in% c(\"not_found\", \"alias_candidate_unconfirmed\", \"reference_missing\"))[c(\"workbook\", \"kind\", \"reference\", \"status\", \"candidates\")])\n")
notebook <- list(cells=cells,metadata=list(kernelspec=list(display_name="R",language="R",name="ir"),language_info=list(name="R")),nbformat=4L,nbformat_minor=5L)
jsonlite::write_json(notebook,"calibration/inventory_eu_legume_futures.ipynb",auto_unbox=TRUE,pretty=TRUE,null="null",na="null")
cat("\n",nrow(trials),"experiments;",nrow(obs),"observation records;",nrow(management),"management events;",nrow(issue_table),"issues.\n")
print(summary)
