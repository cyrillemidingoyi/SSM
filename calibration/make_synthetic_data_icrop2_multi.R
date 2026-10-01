# Synthetic observations for SSM-iCrop2: two wheat cultivars on four sites,
# sowings 2010-2013 (32 situations).
#   Rscript calibration/make_synthetic_data_icrop2_multi.R    (from the project root)
#
# Outputs (calibration/data/icrop2_multi/):
#   synthetic_truth.csv          hidden values, per cultivar
#   observations_synthetic.csv   observations, long format
source("calibration/R/ssm_wrapper.R")
source("calibration/R/ssm_synthetic.R")

dir <- "calibration/data/icrop2_multi"
situations <- ssm_read_situations(file.path(dir, "situations_wheat_multisite.csv"))
# Crop parameters written in the row of each situation's cultivar (column Run!E8).
param_table <- ssm_param_table_row("SSM-iCrop2_2023_2_20", "Crop", row = 72, row_template = "{Run!E8}")
options <- ssm_options(situations,
  param_table = param_table, table = "DailyO",
  summary_vars = ssm_icrop2_summary_vars
)

# Hidden values. Cultivar parameters (tuHAR, frBSG, LAIMX) differ between the
# cultivars; the species parameter IRUE is shared. frBSG only differs from its
# default for Wheat_Irr.
truth <- data.frame(
  cultivar = c("Wheat_Irr", "Wheat_Rfd_mild"),
  crop_row = c(72L, 77L),
  tuHAR = c(2250, 2500),
  frBSG = c(0.63, 0.675),
  LAIMX = c(6.0, 5.0),
  IRUE = c(2.0, 2.0)
)
defaults <- lapply(truth$crop_row, function(r) {
  t <- ssm_param_table_row("SSM-iCrop2_2023_2_20", "Crop", row = r)
  setNames(t$value, t$name)[c("tuHAR", "frBSG", "LAIMX", "IRUE")]
})
long <- do.call(rbind, lapply(seq_len(nrow(truth)), function(i) {
  data.frame(
    cultivar = truth$cultivar[i], crop_row = truth$crop_row[i],
    parameter = c("tuHAR", "frBSG", "LAIMX", "IRUE"),
    type = c("cultivar", "cultivar", "cultivar", "species"),
    default = unname(defaults[[i]]),
    true = unlist(truth[i, c("tuHAR", "frBSG", "LAIMX", "IRUE")]), row.names = NULL
  )
}))
utils::write.csv(long, file.path(dir, "synthetic_truth.csv"), row.names = FALSE)

# per-situation values for the wrapper
values <- truth[match(situations$cultivar, truth$cultivar), c("tuHAR", "frBSG", "LAIMX", "IRUE")]
values <- cbind(situation = situations$situation, values)

units <- c(ssm_units, dtBSG = "days after sowing", dtTSG = "days after sowing", dtHAR = "days after sowing")
obs <- ssm_make_synthetic_obs(
  options, values,
  sampled = list(LAI = "every14", WTOP = "every14", WGRN = "maturity", dtBSG = "stage", dtHAR = "stage"),
  noise = c(LAI = 0.10, WTOP = 0.08, WGRN = 0.06, dtBSG = 1.5, dtHAR = 1.5),
  emergence_var = NULL, maturity_var = "dtHAR", seed = 20261004L
)
rows <- ssm_write_obs(obs, file.path(dir, "observations_synthetic.csv"), situations, units)
cat("observations:", nrow(rows), "values for", length(obs), "situations\n")
print(table(sub("_[0-9]+$", "", rows$situation), rows$variable))
