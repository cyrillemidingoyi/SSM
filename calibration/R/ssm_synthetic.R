# Synthetic observations produced by the SSM model itself.
#
# The model is run with "true" parameter values; selected variables are
# sampled at realistic dates and perturbed with measurement noise. A
# calibration run on these observations must recover the true values, which
# checks the whole chain (wrapper, criterion, optimizer) before real data
# are available.

#' @param model_options ssm_options() result.
#' @param true_params named vector of the true parameter values.
#' @param sampled named list: variable -> sampling ("every14": every 14 days
#'   from emergence to maturity, "daily": every simulated day, "maturity":
#'   the maturity date only, "stage": for a stage variable DTxxx, the date of
#'   that stage, consistent with the noisy value).
#' @param noise named vector of noise levels: coefficient of variation for
#'   continuous variables, standard deviation in days for stage variables (DT*).
#' @param daily_situations situations where "every14" variables are sampled
#'   every day instead (dense series, e.g. from a sensor).
#' @param emergence_var,maturity_var stage variables (days after sowing) that
#'   bound the sampling period; emergence_var = NULL starts at the first day.
ssm_make_synthetic_obs <- function(model_options,
                                   true_params,
                                   sampled = list(
                                     LAI = "every14", WTOP = "every14",
                                     WGRN = "maturity", DTBSG = "stage",
                                     DTMAT = "stage"
                                   ),
                                   noise = c(
                                     LAI = 0.10, WTOP = 0.08, WGRN = 0.06,
                                     DTBSG = 1.5, DTMAT = 1.5
                                   ),
                                   daily_situations = character(),
                                   situation = NULL,
                                   emergence_var = "DTEMR",
                                   maturity_var = "DTMAT",
                                   seed = 1234L) {
  set.seed(seed)
  res <- ssm_wrapper(model_options,
    param_values = true_params, situation = situation,
    var = unique(c(names(sampled), emergence_var, maturity_var))
  )
  if (res$error) stop("simulation with the true parameters failed")
  obs_list <- lapply(names(res$sim_list), function(sit) {
    sim <- res$sim_list[[sit]]
    # without an emergence variable (SSM-iCrop2), sampling starts at the first simulated day
    emergence <- if (is.null(emergence_var)) sim$Date[1] else sim$Date[1] + (sim[[emergence_var]][1] - 1) * 86400
    maturity <- sim$Date[1] + (sim[[maturity_var]][1] - 1) * 86400
    grid14 <- seq(emergence + 7 * 86400, maturity, by = 14 * 86400)
    # observed stages: days after sowing with noise, dated on that day
    stages <- names(sampled)[unlist(sampled) == "stage"]
    stage_value <- sapply(stages, function(v) round(sim[[v]][1] + stats::rnorm(1, 0, noise[[v]])))
    stage_date <- sim$Date[1] + (stage_value - 1) * 86400
    obs <- data.frame(Date = sort(unique(c(grid14, maturity, sim$Date, stage_date))))
    for (v in names(sampled)) {
      if (v %in% stages) {
        obs[[v]] <- ifelse(obs$Date == stage_date[[v]], stage_value[[v]], NA)
        next
      }
      dates <- switch(sampled[[v]],
        every14 = if (sit %in% daily_situations) sim$Date[sim$Date >= emergence & sim$Date <= maturity] else grid14,
        daily = sim$Date,
        maturity = maturity,
        stop("unknown sampling ", sampled[[v]])
      )
      value <- sim[[v]][match(dates, sim$Date)]
      value <- pmax(0, value * (1 + stats::rnorm(length(value), 0, noise[[v]])))
      obs[[v]] <- value[match(obs$Date, dates)]
    }
    obs <- obs[rowSums(!is.na(obs[names(sampled)])) > 0, , drop = FALSE]
    rownames(obs) <- NULL
    obs
  })
  names(obs_list) <- names(res$sim_list)
  obs_list
}
