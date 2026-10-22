# Source after calibration/R/ssm_wrapper.R; example uses the supplied Rabat weather.
# Usage from the project root:
#   source("calibration/R/ssm_wrapper.R")
#   source("calibration/icrop3_options.R")
#   opt <- ssm_icrop3_options()
#   result <- ssm_wrapper(opt, c(PLAPOW.Aguadulce = 2.5, IRUE1 = 1.7),
#                         var = c("LAI", "WGRN", "dtEMR", "R8.MAT"))
# Requires the built CLI and jsonlite. Each situation is one scenario / one
# year. For management 13 the year is Manag!B17 and year count Manag!C17.
# Crop labels: A for wheat, N for legumes, Z for maize. Use one crop family
# per cultivar table and select scientifically relevant parameters only.
# crop_column must contain Excel letters matching the numeric Run!E8 value.
# Yearly stage variables retain their native names, not the old DT* aliases.
# The wrapper does not enforce the single-scenario / single-year settings.
# Test: Rscript --vanilla calibration/tests/test_ssm_wrapper_icrop3.R
ssm_icrop3_situations <- function() {
  data.frame(situation = c("Aguadulce_Rabat_2014", "Fev_de_Fez_Rabat_2014"),
    workbook = "SSM_allcrop_fababean_may2020",
    cultivar = c("Aguadulce", "Fev_de_Fez"), crop_column = c("P", "R"),
    `Run!B5` = "8", `Run!B6` = "1", `Run!B8` = "5",
    `Run!C8` = "13", `Run!D8` = "5", `Run!E8` = c("16", "18"),
    `Manag!B17` = "2014", `Manag!C17` = "1",
    check.names = FALSE, stringsAsFactors = FALSE)
}

ssm_icrop3_options <- function(...) {
  pt <- ssm_cultivar_param_table("SSM_allcrop_fababean_may2020", "Crop",
    c(Aguadulce = "P", Fev_de_Fez = "R"), cultivar_params = "PLAPOW",
    species_params = "IRUE1", layout = "column", label_column = "N",
    row_template = "{crop_column}")
  ssm_options(ssm_icrop3_situations(), param_table = pt,
    table = "DailyO", yearly_table = "YearlyO", ...)
}
