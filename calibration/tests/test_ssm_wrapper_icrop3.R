source("calibration/R/ssm_wrapper.R")
workbook <- "SSM_allcrop_fababean_may2020"
source("calibration/icrop3_options.R")
sit <- ssm_icrop3_situations()
pt <- ssm_param_table_column(workbook, column = "P", label_column = "N")
stopifnot(all(c("PLAPOW", "IRUE1", "IRUE2") %in% pt$name))
stopifnot(pt$reference[pt$name == "PLAPOW"] == "Crop!P9",
          pt$value[pt$name == "PLAPOW"] == 2.7,
          pt$reference[pt$name == "IRUE1"] == "Crop!P23",
          pt$reference[pt$name == "IRUE2"] == "Crop!P24",
          identical(pt, ssm_param_table_column(workbook, column = 16, label_column = 14)))
cpt <- ssm_cultivar_param_table(workbook, "Crop",
  cultivars = c(Aguadulce = "P", Fev_de_Fez = "R"),
  cultivar_params = "PLAPOW", species_params = "IRUE1",
  layout = "column", label_column = "N", row_template = "{crop_column}")
stopifnot(cpt$reference[cpt$name == "IRUE1"] == "Crop!{crop_column}23")
plan <- ssm_build_plan(list(situations = sit, param_table = cpt), sit$situation,
  c(PLAPOW.Aguadulce = 2.5, PLAPOW.Fev_de_Fez = 2.4, IRUE1 = 1.7))
stopifnot(identical(plan[["Crop!P23"]], c("1.7", NA_character_)),
          identical(plan[["Crop!R23"]], c(NA_character_, "1.7")))
cat("ok: parameter columns, cultivar mapping and shared parameter plans\n")
old <- ssm_cultivar_param_table("SSM-iCrop2_2023_2_20", "Crop",
  c(Wheat_Irr = 72L, Wheat_Rfd_mild = 77L),
  cultivar_params = "LAIMX", species_params = "IRUE")
stopifnot(identical(old$reference[old$type == "cultivar"], c("Crop!Q72", "Crop!Q77")),
          old$reference[old$name == "IRUE"] == "Crop!AC{Run!E8}")
cat("ok: existing iCrop2 cultivar references unchanged\n")
exe <- tryCatch(ssm_find_exe(), error = function(e) NULL)
if (is.null(exe)) {
  cat("SKIP: simulation checks require a built ssm CLI (set SSM_EXE)\n")
} else {
  opt <- ssm_options(sit, param_table = cpt, table = "DailyO", yearly_table = "YearlyO", exe = exe)
  result <- ssm_wrapper(opt, var = c("LAI", "WGRN", "dtEMR", "R8.MAT"))
  stopifnot(!result$error, identical(names(result$sim_list), sit$situation))
  x <- result$sim_list[[1]]
  stopifnot(nrow(x) == 218L, all(diff(as.numeric(x$Date)) == 86400),
            format(x$Date[1], "%Y-%m-%d") == "2014-10-02",
            x$dtEMR[1] == 15, x$R8.MAT[1] == 156,
            abs(tail(x$WGRN, 1) - 586.9816381703112) < 1e-7)
  changed <- ssm_wrapper(opt, c(PLAPOW.Aguadulce = 2.3), var = "LAI")
  stopifnot(!changed$error,
    !isTRUE(all.equal(changed$sim_list[[1]]$LAI, result$sim_list[[1]]$LAI)),
    isTRUE(all.equal(changed$sim_list[[2]]$LAI, result$sim_list[[2]]$LAI)))
  cat("ok: dates, Excel baseline, yearly stages and cultivar isolation\n")
}
