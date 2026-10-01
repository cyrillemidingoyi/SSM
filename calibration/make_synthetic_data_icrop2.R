# Synthetic observations for SSM-iCrop2 (irrigated wheat, Gorgan, sowings 2010-2014).
#   Rscript calibration/make_synthetic_data_icrop2.R      (from the project root)
#
# Outputs (calibration/data/icrop2/):
#   synthetic_truth.csv          hidden parameter values
#   observations_synthetic.csv   observations, long format
source("calibration/R/ssm_wrapper.R")
source("calibration/R/ssm_synthetic.R")

dir <- "calibration/data/icrop2"
situations <- ssm_read_situations(file.path(dir, "situations_wheat_gorgan.csv"))
param_table <- ssm_param_table_row("SSM-iCrop2_2023_2_20", "Crop", row = 72) # Wheat_Irr
options <- ssm_options(situations,
  param_table = param_table, table = "DailyO",
  summary_vars = ssm_icrop2_summary_vars
)

# Hidden values: one major parameter per process changed, plus one phenology
# candidate (frBSG) whose effect (about 8 days on dtBSG) is large enough to be
# detected. The other candidates keep their workbook value.
truth <- c(tuHAR = 2250, frBSG = 0.63, LAIMX = 5.5, IRUE = 2.0)
defaults <- setNames(param_table$value[match(names(truth), param_table$name)], names(truth))
utils::write.csv(
  data.frame(
    parameter = names(truth),
    reference = param_table$reference[match(names(truth), param_table$name)],
    default = unname(defaults), true = unname(truth)
  ),
  file.path(dir, "synthetic_truth.csv"),
  row.names = FALSE
)

units <- c(ssm_units, dtBSG = "days after sowing", dtTSG = "days after sowing", dtHAR = "days after sowing")
obs <- ssm_make_synthetic_obs(
  options, truth,
  sampled = list(LAI = "every14", WTOP = "every14", WGRN = "maturity", dtBSG = "stage", dtHAR = "stage"),
  noise = c(LAI = 0.10, WTOP = 0.08, WGRN = 0.06, dtBSG = 1.5, dtHAR = 1.5),
  daily_situations = "wheat_GOL_2012",
  emergence_var = NULL, maturity_var = "dtHAR", seed = 20261003L
)
rows <- ssm_write_obs(obs, file.path(dir, "observations_synthetic.csv"), situations, units)
cat("observations:", nrow(rows), "values for", length(obs), "situations\n")
print(table(rows$situation, rows$variable))
