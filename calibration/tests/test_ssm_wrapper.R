# Tests of the R wrapper. Run from the project root:
#   Rscript calibration/tests/test_ssm_wrapper.R
source("calibration/R/ssm_wrapper.R")
source("calibration/R/ssm_synthetic.R")

check <- function(label, ok) {
  cat(if (isTRUE(ok)) "ok  " else "FAIL", label, "\n")
  if (!isTRUE(ok)) failures <<- failures + 1L
}
failures <- 0L

situations <- ssm_read_situations("calibration/data/situations.csv")
params <- ssm_param_table("SSM_nlm_layer", sheets = c("Crops", "Run"))
check(
  "parameter table maps PLAPOW to Crops:PLAPOW",
  params$reference[params$name == "PLAPOW"] == "Crops:PLAPOW" && params$value[params$name == "PLAPOW"] == 2.24
)
check("non-syntactic labels are prefixed", "Run.Sowing.year" %in% params$name)

opt <- ssm_options(situations, param_table = params)
check("daily variables found", all(c("LAI", "WTOP", "WGRN") %in% opt$daily_vars))

base <- ssm_wrapper(opt, var = c("LAI", "WGRN", "DTMAT"))
check("CroptimizR format", !base$error && CroptimizR:::is.sim(base$sim_list) &&
  identical(names(base$sim_list), situations$situation))
s05 <- base$sim_list$Gorgan_2005
check("2005 season: 166 days, maturity constant", nrow(s05) == 166 && all(s05$DTMAT == 166))
# The macro starts its daily output two days after the sowing DOY (Excel: 2005-352
# for a sowing on DOY 350), see FindSowingDate/Weather in the VBA.
check("dates follow the Excel Outputs sheet", format(s05$Date[1], "%Y-%j") == "2005-352")

changed <- ssm_wrapper(opt, param_values = c(PLAPOW = 2.1), situation = "Gorgan_2005", var = "LAI")
check("a parameter changes the results", max(changed$sim_list$Gorgan_2005$LAI) < max(s05$LAI))
by_ref <- ssm_wrapper(opt, param_values = c(`Crops:PLAPOW` = 2.1), situation = "Gorgan_2005", var = "LAI")
check(
  "a reference can be used as parameter name",
  identical(by_ref$sim_list$Gorgan_2005$LAI, changed$sim_list$Gorgan_2005$LAI)
)

per_sit <- data.frame(situation = c("Gorgan_2004", "Gorgan_2005"), PLAPOW = c(2.24, 2.1))
mixed <- ssm_wrapper(opt, param_values = per_sit, situation = c("Gorgan_2004", "Gorgan_2005"), var = "LAI")
check("values per situation", identical(mixed$sim_list$Gorgan_2005$LAI, changed$sim_list$Gorgan_2005$LAI) &&
  identical(mixed$sim_list$Gorgan_2004$LAI, base$sim_list$Gorgan_2004$LAI))

ext <- ssm_options(situations,
  param_table = params,
  extend_dates = list(Gorgan_2005 = as.POSIXct("2006-07-01", tz = "UTC"))
)
e <- ssm_wrapper(ext, situation = "Gorgan_2005", var = "WGRN")$sim_list$Gorgan_2005
check("extension to a later observation date", tail(e$Date, 1) == as.POSIXct("2006-07-01", tz = "UTC") &&
  tail(e$WGRN, 1) == tail(s05$WGRN, 1))

dup <- tryCatch(ssm_wrapper(opt, param_values = c(PLAPOW = 2.24, PLAPOW = 2.1), situation = "Gorgan_2005", var = "LAI"),
  error = function(e) conditionMessage(e)
)
check("a parameter given twice is an error", is.character(dup) && grepl("given twice", dup))

bad <- ssm_wrapper(opt, param_values = c(`Run:Sowing DOY` = 400), situation = c("Gorgan_2004", "Gorgan_2005"), var = "LAI")
check("a failed situation sets error and is dropped", bad$error && length(bad$sim_list) == 0L)

obs <- ssm_make_synthetic_obs(opt, c(PLAPOW = 2.1),
  situation = c("Gorgan_2004", "Gorgan_2005"),
  daily_situations = "Gorgan_2005"
)
f <- tempfile(fileext = ".csv")
ssm_write_obs(obs, f, situations, ssm_units)
back <- ssm_read_obs(f, situations)
check(
  "observations round-trip through the long CSV format",
  CroptimizR:::is.obs(back) && all.equal(back$Gorgan_2004$WGRN, obs$Gorgan_2004$WGRN, tolerance = 1e-5) &&
    nrow(back$Gorgan_2005) > nrow(back$Gorgan_2004)
)

crit <- CroptimizR::crit_ols(
  sim_list = ssm_wrapper(opt, c(PLAPOW = 2.1), var = "WGRN", situation = names(obs))$sim_list,
  obs_list = lapply(back, function(x) x[c("Date", "WGRN")][!is.na(x$WGRN), ])
)
check("criterion is finite", is.finite(crit))

# ---- SSM-iCrop2: parameters per crop row, DailyO table, dates across the new year
icrop_sit <- ssm_read_situations("calibration/data/icrop2/situations_wheat_gorgan.csv")
icrop_pt <- ssm_param_table_row("SSM-iCrop2_2023_2_20", "Crop", row = 72)
check(
  "iCrop2 crop parameters read on the crop row",
  icrop_pt$reference[icrop_pt$name == "IRUE"] == "Crop!AC72" && icrop_pt$value[icrop_pt$name == "tuHAR"] == 2400
)
icrop_opt <- ssm_options(icrop_sit, param_table = icrop_pt, table = "DailyO", yearly_table = "YearlyO")
check(
  "iCrop2 text columns are not daily variables",
  "LAI" %in% icrop_opt$daily_vars && !any(c("Location", "Crop", "Soil") %in% icrop_opt$daily_vars)
)
w <- ssm_wrapper(icrop_opt, situation = "wheat_GOL_2010", var = c("LAI", "WGRN", "dtHAR"))$sim_list$wheat_GOL_2010
check(
  "iCrop2 dates cross the new year day by day",
  format(w$Date[1], "%Y-%m-%d") == "2010-11-08" && all(diff(as.numeric(w$Date)) == 86400) &&
    nrow(w) == w$dtHAR[1]
)
w2 <- ssm_wrapper(icrop_opt, c(tuHAR = 2200), situation = "wheat_GOL_2010", var = "dtHAR")$sim_list$wheat_GOL_2010
check("iCrop2 crop parameter changes the harvest date", w2$dtHAR[1] < w$dtHAR[1])

# ---- SSM-iCrop2, several cultivars on several sites
multi_sit <- ssm_read_situations("calibration/data/icrop2_multi/situations_wheat_multisite.csv")
cpt <- ssm_cultivar_param_table("SSM-iCrop2_2023_2_20", "Crop", c(Wheat_Irr = 72L, Wheat_Rfd_mild = 77L),
  cultivar_params = "LAIMX", species_params = "IRUE"
)
check(
  "cultivar parameters get one name and one row per cultivar",
  identical(cpt$reference[cpt$name %in% c("LAIMX.Wheat_Irr", "LAIMX.Wheat_Rfd_mild")], c("Crop!Q72", "Crop!Q77")) &&
    identical(cpt$value[cpt$name == "LAIMX.Wheat_Rfd_mild"], 5.5) && cpt$reference[cpt$name == "IRUE"] == "Crop!AC{Run!E8}"
)
multi_opt <- ssm_options(multi_sit, param_table = cpt, table = "DailyO", yearly_table = "YearlyO")
two <- c("Wheat_Irr_Gorgan_2010", "Wheat_Rfd_mild_Gorgan_2010")
plan <- ssm_build_plan(multi_opt, two, c(LAIMX.Wheat_Irr = 5, LAIMX.Wheat_Rfd_mild = 4, IRUE = 2))
check(
  "species parameter written in the row of each situation's cultivar",
  identical(plan[["Crop!AC72"]], c("2", NA)) && identical(plan[["Crop!AC77"]], c(NA, "2"))
)
mx <- ssm_wrapper(multi_opt, c(LAIMX.Wheat_Irr = 5, LAIMX.Wheat_Rfd_mild = 4), situation = two, var = "MXLAI")$sim_list
check(
  "each cultivar parameter acts on its own cultivar",
  mx[[1]]$MXLAI[1] > 4.5 && mx[[1]]$MXLAI[1] <= 5 && mx[[2]]$MXLAI[1] > 3.5 && mx[[2]]$MXLAI[1] <= 4
)

exp_dir <- file.path(tempdir(), "calibrated")
exp <- ssm_write_calibrated(multi_opt, c(LAIMX.Wheat_Irr = 5, IRUE = 2), exp_dir, situation = two)
check(
  "calibrated values exported as cells, --set options and plan",
  identical(exp$cells$cell, c("Crop!Q72", "Crop!AC72", "Crop!AC77")) &&
    identical(readLines(file.path(exp_dir, "calibrated_set.txt"))[1], "--set 'Crop!Q72=5'") &&
    file.exists(file.path(exp_dir, "calibrated_plan.csv"))
)

# ---- yearly results by column name: SSM-iCrop2N has another YearlyO layout
# Scenario row 8 (wheat, Gorgan) with management row 25: same management with
# nitrogen simulated (Manag!U25 = 2, fertilizer row 15), one year.
n_sit <- data.frame(situation = "wheat_GOL_2010_N", workbook = "SSM-iCrop2N_2022_05_29",
                    `Run!B5` = "8", `Run!B6` = "1", `Run!C8` = "25", `Manag!D25` = "2010", `Manag!E25` = "1",
                    check.names = FALSE, stringsAsFactors = FALSE)
n_opt <- ssm_options(n_sit, table = "DailyO", yearly_table = "YearlyO")
check("iCrop2 options: no SSM stage cells, no text columns",
      !any(c("DTEMR", "DTMAT", "Location", "Crop") %in% names(n_opt$summary_vars)) &&
        identical(opt$summary_vars, ssm_default_summary_vars))
check("yearly columns located by name in each model",
      n_opt$summary_vars[["MXLAI"]] == "YearlyO!Y2" && icrop_opt$summary_vars[["MXLAI"]] == "YearlyO!AF2" &&
        n_opt$summary_vars[["ISOLN"]] == "YearlyO!AH2")
# NGRN and CNUP are also daily variables (with nitrogen on): their daily values are used.
nw <- ssm_wrapper(n_opt, var = c("LAI", "MXLAI", "NGRN", "CNUP", "ISOLN", "dtHAR"))$sim_list[[1]]
# The N values are not compared with Excel: the regression of SSM-iCrop2N does
# not cover a management with nitrogen yet.
check("iCrop2N: maximum LAI and nitrogen results read by name",
      abs(nw$MXLAI[1] - max(nw$LAI)) < 1e-9 && tail(nw$NGRN, 1) > 0 && tail(nw$CNUP, 1) > 0 &&
        nw$ISOLN[1] > 0 && nrow(nw) == nw$dtHAR[1])

cat(if (failures == 0L) "all tests passed\n" else sprintf("%d test(s) failed\n", failures))
quit(status = if (failures == 0L) 0L else 1L)
