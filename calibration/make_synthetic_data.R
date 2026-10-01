# Generates the synthetic observation set and the templates.
#   Rscript calibration/make_synthetic_data.R      (from the project root)
#
# Outputs:
#   calibration/data/synthetic_truth.csv        true parameter values
#   calibration/data/observations_synthetic.csv observations (long format)
#   calibration/templates/observations_template.csv
#   calibration/templates/situations_template.csv
source("calibration/R/ssm_wrapper.R")
source("calibration/R/ssm_synthetic.R")

situations <- ssm_read_situations("calibration/data/situations.csv")
param_table <- ssm_param_table("SSM_nlm_layer", sheets = "Crops")
options <- ssm_options(situations, param_table = param_table)

# "True" values, different from the workbook defaults.
truth <- c(tuEMRTLM = 680, PLAPOW = 2.10, IRUE = 2.00)
defaults <- setNames(param_table$value[match(names(truth), param_table$name)], names(truth))
utils::write.csv(
  data.frame(
    parameter = names(truth), reference = param_table$reference[match(names(truth), param_table$name)],
    default = unname(defaults), true = unname(truth)
  ),
  "calibration/data/synthetic_truth.csv",
  row.names = FALSE
)

obs <- ssm_make_synthetic_obs(options, truth, daily_situations = "Gorgan_2005", seed = 20261001L)
rows <- ssm_write_obs(obs, "calibration/data/observations_synthetic.csv", situations, ssm_units)
cat("observations:", nrow(rows), "values for", length(obs), "situations\n")
print(table(rows$situation, rows$variable))

# ---- templates
example <- rows[rows$situation == "Gorgan_2004", , drop = FALSE]
pick <- rbind(
  head(example[example$variable == "LAI", ], 2), head(example[example$variable == "WTOP", ], 2),
  example[example$variable %in% c("WGRN", "DTBSG", "DTMAT"), ]
)
template <- data.frame(
  situation = pick$situation, site = pick$site, year = pick$year, date = pick$date,
  variable = pick$variable, value = pick$value, unit = pick$unit, sd = "",
  comment = ifelse(pick$variable %in% c("DTBSG", "DTMAT"),
    "stage: days after sowing, dated on the observed stage",
    ifelse(pick$variable == "WGRN", "grain yield at harvest (dry matter)",
      "sampling date of the measurement"
    )
  ),
  stringsAsFactors = FALSE
)
utils::write.csv(template, "calibration/templates/observations_template.csv", row.names = FALSE, na = "")

utils::write.csv(data.frame(
  situation = c("SiteA_2021", "SiteA_2022", "SiteB_2022"),
  site = c("SiteA", "SiteA", "SiteB"),
  year = c(2021, 2022, 2022),
  workbook = c("SSM_nlm_layer", "SSM_nlm_layer", "path/to/SiteB_workbook"),
  `Run:Sowing year` = c(2021, 2022, 2022),
  `Run:Sowing DOY` = c(320, 335, 330),
  `Run!B9` = c(300, 300, 250),
  `Run:water` = c(2, 2, 1),
  `Run:nitrogen` = c(2, 2, 2),
  comment = c(
    "rainfed, workbook weather must cover the season",
    "", "own workbook copy with the weather and soil of site B"
  ),
  check.names = FALSE
), "calibration/templates/situations_template.csv", row.names = FALSE, na = "")
cat("templates written\n")

# ---- second set, for the multi-step notebook (calibrate_ssm_multistep.ipynb)
# One phenology candidate (tuTSGMAT) also differs from its default, so that
# the parameter selection has a candidate to retain; the other candidates keep
# their default value and should be rejected.
truth_ms <- c(tuEMRTLM = 680, tuTSGMAT = 255, PLAPOW = 2.10, IRUE = 2.00)
defaults_ms <- setNames(param_table$value[match(names(truth_ms), param_table$name)], names(truth_ms))
utils::write.csv(
  data.frame(
    parameter = names(truth_ms),
    reference = param_table$reference[match(names(truth_ms), param_table$name)],
    default = unname(defaults_ms), true = unname(truth_ms)
  ),
  "calibration/data/synthetic_truth_multistep.csv",
  row.names = FALSE
)
obs_ms <- ssm_make_synthetic_obs(
  options, truth_ms,
  sampled = list(
    LAI = "every14", WTOP = "every14", WGRN = "maturity",
    DTBSG = "stage", DTTSG = "stage", DTMAT = "stage"
  ),
  noise = c(LAI = 0.10, WTOP = 0.08, WGRN = 0.06, DTBSG = 1.5, DTTSG = 1.5, DTMAT = 1.5),
  daily_situations = "Gorgan_2005", seed = 20261002L
)
rows_ms <- ssm_write_obs(obs_ms, "calibration/data/observations_synthetic_multistep.csv", situations, ssm_units)
cat("multi-step observations:", nrow(rows_ms), "values\n")
print(table(rows_ms$situation, rows_ms$variable))
