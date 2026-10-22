# Verification of the read-only inventory, run after audit_eu_legume_futures.R.
p <- "calibration/data/eu_legume_futures_inventory"
t <- readRDS(file.path(p,"situations_inventory.rds"))
o <- readRDS(file.path(p,"observations_inventory.rds"))
m <- readRDS(file.path(p,"management_inventory.rds"))
f <- readRDS(file.path(p,"file_inventory.rds"))
r <- readRDS(file.path(p,"file_references.rds"))
i <- readRDS(file.path(p,"issues.rds"))
raw <- readRDS(file.path(p,"raw_excel_sheets.rds"))
excluded <- readRDS(file.path(p,"excluded_sheet_rows.rds"))
stopifnot(nrow(t)==581L, nrow(o)==3207L, nrow(m)==297L,
  !anyDuplicated(t$situation), all(o$situation %in% t$situation),
  all(m$situation %in% t$situation), !any(t$simulation_ready),
  nrow(f)==357L, sum(f$kind=="climate")==174L, sum(f$kind=="soil")==183L,
  nrow(r)==2*nrow(t), all(excluded$physical_rows==excluded$retained+excluded$excluded),
  length(raw)==72L)
# Files with a tab delimiter and alternative headers are genuinely parsed.
dwd <- f[f$kind=="climate" & f$name=="climate_als.csv",]
stopifnot(nrow(dwd)==1L, dwd$delimiter=="\t", dwd$parse_problem=="",
          dwd$date_min==as.Date("1951-01-01"), !dwd$has_units_row)
# Files without a units row must retain their first observation.
bob <- f[f$kind=="climate" & f$name=="climate_bob.csv",]
stopifnot(bob$date_min==as.Date("2021-01-01"))
soil <- f[f$kind=="soil" & f$name=="soil_als.csv",]
stopifnot(soil$parse_problem=="", soil$has_units_row)
# Unit conversion is distinct from the original value, and dates stay original.
converted <- o$sheet %in% c("Biomass","Yield") & o$unit_raw=="kg/ha" & is.finite(o$value)
stopifnot(all(abs(o$value_ssm_units[converted]-o$value[converted]/10)<1e-9),
  sum(i$code=="positive_biomass_or_yield_on_sowing_date")==2L)
# Candidate aliases must not acquire an accepted matched_file.
candidates <- r$status=="alias_candidate_unconfirmed"
stopifnot(all(is.na(r$matched_file[candidates])))
# The requested split remains unchanged, including soybean's 70/97 split.
s <- t[t$workbook=="Soybean",]
stopifnot(sum(s$dataset=="Calibration")==70L, sum(s$dataset=="Evaluation")==97L)
prov <- readRDS(file.path(p,"provenance.rds"))
stopifnot(!prov$simulations_run)
current <- unname(tools::md5sum(prov$source_files$path))
stopifnot(identical(current,prov$source_files$md5))
before <- file.path(Sys.getenv("TEMP"),"eu_legume_source_before.rds")
if(file.exists(before)) stopifnot(identical(readRDS(before)$source_files,prov$source_files))
cat("Inventory checks passed: source traceability, links, dates, units, aliases and no source changes.\n")
