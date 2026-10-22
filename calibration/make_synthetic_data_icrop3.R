# Synthetic observations, not field measurements. Run from the project root:
# Rscript --vanilla calibration/make_synthetic_data_icrop3.R
source("calibration/R/ssm_wrapper.R")
out_dir <- Sys.getenv("SSM_ICROP3_DATA", "calibration/data/icrop3")
dir.create(out_dir, recursive = TRUE, showWarnings = FALSE)
mes_situations <- data.frame(
  situation = "Aguadulce_Rabat_2014", workbook = "SSM_allcrop_fababean_may2020",
  cultivar = "Aguadulce", site = "Rabat", year = "2014", crop_column = "P",
  `Run!B5` = "8", `Run!B6` = "1", `Run!B8` = "5", `Run!C8` = "13",
  `Run!D8` = "5", `Run!E8` = "16", `Manag!B17` = "2014", `Manag!C17` = "1",
  `Manag!E17` = "336",
  check.names = FALSE, stringsAsFactors = FALSE)
mes_parametres <- ssm_param_table_column(
  "SSM_allcrop_fababean_may2020", "Crop", column = "P", label_column = "N")
opt <- ssm_options(mes_situations, param_table = mes_parametres,
  table = "DailyO", yearly_table = "YearlyO")
truth <- c(bdEMRR1 = 23, bdR5R7 = 27, PLAPOW = 2.55,
           SLA = 0.029, IRUE1 = 2, KPAR = 0.73, PDHI = 0.011)
stages <- c("dtEMR", "R1.SEL.SIL", "R3.EAR", "R5.BSG", "R7.PM", "R8.MAT")
res <- ssm_wrapper(opt, param_values = truth,
  var = c("LAI", "WTOP", "WGRN", stages))
stopifnot(!res$error)
sim <- res$sim_list[[1]]
# Fixed sowing (management FixFind=0), DOY 336 in 2014. DailyO also includes
# pre-sowing soil balances; its first date is NOT the sowing date.
sowing <- as.POSIXct("2014-12-02", tz = "UTC")
emergence <- sowing + sim$dtEMR[1] * 86400
maturity <- sowing + sim$R8.MAT[1] * 86400
stopifnot(maturity == tail(sim$Date, 1), emergence > sowing)
set.seed(20261016L)
rows <- list()
add <- function(variable, dates, values, unit, sd) {
  stopifnot(length(dates) == length(values), all(is.finite(values)))
  rows[[length(rows) + 1L]] <<- data.frame(
    situation = mes_situations$situation, date = format(dates, "%Y-%m-%d", tz = "UTC"),
    variable = variable, value = values, site = "Rabat", year = 2014,
    unit = unit, sd = sd, synthetic = TRUE, seed = 20261016L,
    comment = "Synthetic model output with noise; not field measurements",
    stringsAsFactors = FALSE)
}
for (v in stages) {
  days <- max(1, round(sim[[v]][1] + rnorm(1, sd = 1)))
  add(v, sowing + days * 86400, days, "days after sowing", 1)
}
for (v in c("LAI", "WTOP", "WGRN")) {
  dates <- if (v == "WGRN") {
    maturity - c(28, 14, 0) * 86400
  } else {
    seq(emergence + 7 * 86400, maturity, by = (if (v == "LAI") 7 else 14) * 86400)
  }
  values <- sim[[v]][match(dates, sim$Date)]
  sd <- pmax(values * 0.05, if (v == "LAI") 0.02 else 1)
  add(v, dates, pmax(0, values + rnorm(length(values), sd = sd)),
      if (v == "LAI") "m2/m2" else "g/m2", sd)
}
observations <- do.call(rbind, rows)
observations <- observations[order(observations$date, observations$variable), ]
defaults <- mes_parametres[match(names(truth), mes_parametres$name), ]
stopifnot(!anyNA(defaults$name))
# Validate the long format via the common reader in the temporary directory.
# This workspace refuses creation of CSV files; use genuine RDS objects for
# persistent data (not CSV files with a different extension).
csv <- tempfile(fileext = ".csv")
utils::write.csv(observations, csv, row.names = FALSE)
obs <- ssm_read_obs(csv, mes_situations)
unlink(csv)
saveRDS(mes_situations, file.path(out_dir, "situations_aguadulce_rabat.rds"))
saveRDS(obs, file.path(out_dir, "observations_synthetic_aguadulce.rds"))
saveRDS(observations, file.path(out_dir, "observations_synthetic_aguadulce_long.rds"))
saveRDS(data.frame(parameter = names(truth), reference = defaults$reference,
  default = defaults$value, true = unname(truth)),
  file.path(out_dir, "synthetic_truth_aguadulce.rds"))
stopifnot(length(obs) == 1L, all(observations$value >= 0),
          !anyDuplicated(observations[c("situation", "date", "variable")]))
print(table(observations$variable))
cat(nrow(observations), "synthetic observations written to", out_dir, "\n")
