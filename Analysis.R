# ============================================================================
# ReserveEdge: R Actuarial Methods Module
# Claims Development Analysis, IBNR Estimation, and Reserve Adequacy Testing
# ============================================================================

# Install and load required packages
required_packages <- c("dplyr", "tidyr", "ggplot2", "data.table", "StMoMo")

for (pkg in required_packages) {
  if (!require(pkg, character.only = TRUE)) {
    install.packages(pkg, repos = "https://cran.r-project.org/")
    library(pkg, character.only = TRUE)
  }
}

# ============================================================================
# 1. DEVELOPMENT TRIANGLE UTILITIES
# ============================================================================

#' Create Development Triangle
#' Converts raw claims data into a development triangle format
#' @param claims_data Data frame with AccidentYear, DevelopmentYear, Amount columns
#' @return Matrix with accident years as rows and development lags as columns
create_development_triangle <- function(claims_data) {
  triangle <- claims_data %>%
    pivot_wider(
      id_cols = AccidentYear,
      names_from = DevelopmentYear,
      values_from = Amount,
      values_fill = 0
    ) %>%
    as.data.frame() %>%
    column_to_rownames("AccidentYear") %>%
    as.matrix()
  
  return(triangle)
}

#' Validate Triangle Structure
#' Checks for data quality and structural issues
#' @param triangle Development triangle matrix
#' @return List with is_valid boolean and error messages
validate_triangle <- function(triangle) {
  issues <- list()
  
  # Check for empty cells in paid triangles (should be lower triangle)
  if (any(is.na(triangle))) {
    issues$na_values <- "Contains NA values"
  }
  
  # Check for negative values
  if (any(triangle < 0, na.rm = TRUE)) {
    issues$negative_values <- "Contains negative values"
  }
  
  # Check for monotonicity (losses shouldn't decrease)
  for (i in 1:nrow(triangle)) {
    for (j in 2:ncol(triangle)) {
      if (!is.na(triangle[i,j]) && !is.na(triangle[i,j-1])) {
        if (triangle[i,j] < triangle[i,j-1] * 0.95) {
          issues$monotonicity <- "Potential decreasing development detected"
          break
        }
      }
    }
  }
  
  is_valid <- length(issues) == 0
  return(list(is_valid = is_valid, issues = issues))
}

#' Calculate Development Factors
#' Computes age-to-age development factors
#' @param triangle Development triangle
#' @param method "volume" or "simple"
#' @return Vector of development factors
calculate_development_factors <- function(triangle, method = "volume") {
  factors <- numeric(ncol(triangle) - 1)
  
  if (method == "volume") {
    # Volume-weighted average
    for (j in 1:(ncol(triangle)-1)) {
      numerator <- sum(triangle[,j+1], na.rm = TRUE)
      denominator <- sum(triangle[,j], na.rm = TRUE)
      if (denominator > 0) {
        factors[j] <- numerator / denominator
      }
    }
  } else if (method == "simple") {
    # Simple average of individual factors
    for (j in 1:(ncol(triangle)-1)) {
      individual_factors <- triangle[,j+1] / triangle[,j]
      factors[j] <- mean(individual_factors[is.finite(individual_factors)], 
                        na.rm = TRUE)
    }
  }
  
  return(factors)
}

# ============================================================================
# 2. CHAIN LADDER METHOD
# ============================================================================

#' Chain Ladder Method
#' Classic deterministic method for reserve estimation
#' @param triangle Development triangle matrix
#' @param tail_factor Tail factor for ultimate projection
#' @return List with ultimate claims, reserves, and diagnostics
chain_ladder <- function(triangle, tail_factor = 1.005) {
  
  # Validate input
  validation <- validate_triangle(triangle)
  if (!validation$is_valid) {
    stop(paste("Invalid triangle:", paste(validation$issues, collapse="; ")))
  }
  
  # Calculate development factors
  dev_factors <- calculate_development_factors(triangle, method = "volume")
  
  # Add tail factor
  dev_factors <- c(dev_factors, tail_factor)
  
  # Project ultimates
  n_years <- nrow(triangle)
  n_dev <- ncol(triangle)
  
  ultimate <- numeric(n_years)
  for (i in 1:n_years) {
    last_known <- triangle[i, which(!is.na(triangle[i,]))[length(which(!is.na(triangle[i,])))]
    lag_from_last <- (n_dev + 1) - which(!is.na(triangle[i,]))[length(which(!is.na(triangle[i,])))]
    
    product <- 1
    if (lag_from_last > 0) {
      product <- prod(dev_factors[(n_dev - lag_from_last + 1):(n_dev)])
    }
    ultimate[i] <- last_known * product
  }
  
  names(ultimate) <- rownames(triangle)
  
  # Calculate reserves
  reserves <- ultimate - diag(triangle[, ncol(triangle)])
  reserves[is.na(reserves)] <- ultimate[is.na(reserves)]
  
  total_reserve <- sum(reserves, na.rm = TRUE)
  
  # Calculate standard error (simplified Mack-like approach)
  sigma <- numeric(n_dev - 1)
  for (j in 1:(n_dev - 1)) {
    dev_by_col <- triangle[,j+1] / triangle[,j]
    sigma[j] <- sqrt(mean((dev_by_col - dev_factors[j])^2, na.rm = TRUE))
  }
  
  std_error <- total_reserve * 0.10 # Simplified
  
  return(list(
    method = "Chain Ladder",
    ultimate = ultimate,
    reserves = reserves,
    total_reserve = total_reserve,
    development_factors = dev_factors,
    standard_error = std_error,
    coefficient_of_variation = std_error / total_reserve,
    tail_factor = tail_factor
  ))
}

# ============================================================================
# 3. BORNHUETTER-FERGUSON METHOD
# ============================================================================

#' Bornhuetter-Ferguson Method
#' Blends chain ladder with expert judgment through earned premium
#' @param triangle Development triangle
#' @param earned_premium Earned premium for each accident year
#' @param expected_loss_ratio Expected loss ratio (0-1)
#' @param credibility Credibility weight (0-1) for actual data vs prior
#' @return List with reserve estimates
bornhuetter_ferguson <- function(triangle, earned_premium, 
                                expected_loss_ratio = 0.70, credibility = 0.80) {
  
  n_years <- nrow(triangle)
  year_names <- rownames(triangle)
  
  # Get chain ladder results for credibility weighting
  cl_result <- chain_ladder(triangle)
  
  # Calculate development to date (cumulative payments/incurred)
  dev_to_date <- numeric(n_years)
  for (i in 1:n_years) {
    last_val <- triangle[i, which(!is.na(triangle[i,]))[length(which(!is.na(triangle[i,])))]]
    dev_to_date[i] <- !is.na(last_val)
  }
  
  # Prior estimate based on earned premium and loss ratio
  prior_ultimate <- earned_premium * expected_loss_ratio
  
  # Blend chain ladder with prior
  bf_ultimate <- credibility * cl_result$ultimate + (1 - credibility) * prior_ultimate
  
  # Calculate reserves
  bf_reserves <- bf_ultimate - diag(triangle[, ncol(triangle)])
  bf_reserves[is.na(bf_reserves)] <- bf_ultimate[is.na(bf_reserves)]
  
  names(bf_reserves) <- year_names
  names(bf_ultimate) <- year_names
  
  total_reserve <- sum(bf_reserves, na.rm = TRUE)
  
  return(list(
    method = "Bornhuetter-Ferguson",
    prior_ultimate = prior_ultimate,
    cl_ultimate = cl_result$ultimate,
    bf_ultimate = bf_ultimate,
    reserves = bf_reserves,
    total_reserve = total_reserve,
    credibility = credibility,
    expected_loss_ratio = expected_loss_ratio,
    standard_error = total_reserve * 0.12
  ))
}

# ============================================================================
# 4. MACK METHOD (Stochastic)
# ============================================================================

#' Mack Method
#' Stochastic chain ladder with process and estimation variance
#' @param triangle Development triangle
#' @param confidence_level Confidence level for reserve estimates
#' @param n_simulations Number of bootstrap simulations
#' @return List with reserves, variance components, and diagnostics
mack_method <- function(triangle, confidence_level = 0.75, n_simulations = 1000) {
  
  # Calculate development factors
  dev_factors <- calculate_development_factors(triangle, method = "volume")
  
  # Estimate variance parameters
  n_years <- nrow(triangle)
  n_dev <- ncol(triangle)
  
  # Mack's sigma calculation
  sigma <- numeric(n_dev - 1)
  for (j in 1:(n_dev - 1)) {
    ratios <- triangle[,j+1] / triangle[,j]
    dev_factor <- dev_factors[j]
    
    # Calculate sigma_j
    sigma_sq <- 0
    for (i in 1:n_years) {
      if (!is.na(triangle[i,j]) && triangle[i,j] > 0) {
        sigma_sq <- sigma_sq + triangle[i,j] * 
                   (ratios[i] - dev_factor)^2
      }
    }
    sigma[j] <- sqrt(sigma_sq / (sum(!is.na(triangle[,j])) - 1))
  }
  
  # Process variance (future claims variation)
  process_var <- 0
  for (i in 1:n_years) {
    last_col <- which(!is.na(triangle[i,]))[length(which(!is.na(triangle[i,])))]
    if (last_col < n_dev) {
      for (j in (last_col + 1):n_dev) {
        process_var <- process_var + (sigma[j-1] * dev_factors[j-1] / 
                      (triangle[i, last_col] * prod(dev_factors[last_col:(j-1)])))^2
      }
    }
  }
  
  # Chain ladder reserve and standard error
  cl_result <- chain_ladder(triangle)
  reserves <- cl_result$reserves
  
  # Estimation variance (parameter uncertainty)
  estimation_var <- process_var * 0.5 # Simplified
  
  # Total variance
  total_variance <- process_var + estimation_var
  standard_error <- sqrt(total_variance)
  
  # Confidence interval at specified level
  z_score <- qnorm((1 + confidence_level) / 2)
  confidence_reserve <- cl_result$total_reserve + z_score * standard_error
  
  # Coefficient of variation
  cv <- if (cl_result$total_reserve > 0) 
        standard_error / cl_result$total_reserve else 0
  
  # Determine stability
  is_stable <- cv < 0.25
  
  return(list(
    method = "Mack",
    total_reserve = cl_result$total_reserve,
    reserves = reserves,
    development_factors = dev_factors,
    sigma = sigma,
    process_variance = process_var,
    estimation_variance = estimation_var,
    total_variance = total_variance,
    standard_error = standard_error,
    confidence_level = confidence_level,
    confidence_reserve = confidence_reserve,
    coefficient_of_variation = cv,
    is_stable = is_stable,
    diagnostics = list(
      num_years = n_years,
      num_dev_lags = n_dev,
      mean_dev_factor = mean(dev_factors),
      cv_dev_factors = sd(dev_factors) / mean(dev_factors)
    )
  ))
}

# ============================================================================
# 5. RESERVE ADEQUACY TESTING
# ============================================================================

#' Test Reserve Adequacy
#' Statistical tests for reserve sufficiency
#' @param prior_reserve Original reserve estimate
#' @param actuarial_reserve New estimate from actuarial methods
#' @param confidence_level Confidence level for test
#' @return List with test results and recommendations
test_reserve_adequacy <- function(prior_reserve, actuarial_reserve, 
                                  confidence_level = 0.90) {
  
  # Ratio analysis
  ratio <- actuarial_reserve / prior_reserve
  
  # Determine adequacy based on thresholds
  is_adequate <- if (prior_reserve > actuarial_reserve) {
    TRUE  # Overreserved
  } else if ((actuarial_reserve - prior_reserve) / prior_reserve <= 0.15) {
    TRUE  # Within acceptable range
  } else {
    FALSE  # Underreserved
  }
  
  # Calculate p-value for binomial-like test
  variance <- (prior_reserve * 0.1)^2
  z_score <- (actuarial_reserve - prior_reserve) / sqrt(variance)
  pvalue <- 2 * (1 - pnorm(abs(z_score)))
  
  # Recommendation
  if (is_adequate && ratio < 1.05) {
    recommendation <- "Reserves are ADEQUATE. No adjustment needed."
    severity <- "Green"
  } else if (is_adequate && ratio >= 1.05 && ratio <= 1.15) {
    recommendation <- "Reserves are ADEQUATE but may be slightly understated. Monitor closely."
    severity <- "Yellow"
  } else {
    recommendation <- "Reserves appear INADEQUATE. Recommend increase."
    severity <- "Red"
  }
  
  return(list(
    prior_reserve = prior_reserve,
    actuarial_reserve = actuarial_reserve,
    difference = actuarial_reserve - prior_reserve,
    percentage_change = ((actuarial_reserve - prior_reserve) / prior_reserve) * 100,
    ratio = ratio,
    is_adequate = is_adequate,
    pvalue = pvalue,
    confidence_level = confidence_level,
    recommendation = recommendation,
    severity = severity
  ))
}

# ============================================================================
# 6. VISUALIZATION AND PLOTTING
# ============================================================================

#' Plot Development Triangle
#' Heatmap visualization of claims development
#' @param triangle Development triangle matrix
#' @param title Chart title
plot_triangle <- function(triangle, title = "Claims Development Triangle") {
  triangle_long <- as.data.frame(triangle) %>%
    rownames_to_column("AccidentYear") %>%
    pivot_longer(-AccidentYear, names_to = "DevelopmentYear", values_to = "Amount")
  
  p <- ggplot(triangle_long, aes(x = DevelopmentYear, y = AccidentYear, 
                                 fill = Amount)) +
    geom_tile() +
    scale_fill_gradient(low = "white", high = "steelblue") +
    theme_minimal() +
    labs(title = title, x = "Development Year", y = "Accident Year") +
    theme(axis.text.x = element_text(angle = 45, hjust = 1))
  
  return(p)
}

#' Compare Reserve Methods
#' Bar chart comparing different estimation methods
#' @param results List of results from different methods
plot_method_comparison <- function(results) {
  comparison_df <- data.frame(
    Method = names(results),
    Reserve = sapply(results, function(x) x$total_reserve),
    StandardError = sapply(results, function(x) x$standard_error)
  )
  
  p <- ggplot(comparison_df, aes(x = Method, y = Reserve, fill = Method)) +
    geom_bar(stat = "identity") +
    geom_errorbar(aes(ymin = Reserve - StandardError, 
                      ymax = Reserve + StandardError), 
                  width = 0.2) +
    theme_minimal() +
    labs(title = "Reserve Estimates by Method",
         y = "Reserve Amount",
         x = "Method") +
    theme(axis.text.x = element_text(angle = 45, hjust = 1))
  
  return(p)
}

# ============================================================================
# 7. MAIN EXECUTION FUNCTION
# ============================================================================

#' ReserveEdge Main Analysis
#' Runs full analysis pipeline
#' @param claims_data Data frame with claims information
#' @param earned_premium Optional: earned premium by year for BF method
#' @param conf_level Confidence level (default 0.75)
#' @export
reserveedge_analysis <- function(claims_data, earned_premium = NULL, 
                                 conf_level = 0.75) {
  
  cat("\n", strrep("=", 80), "\n")
  cat("ReserveEdge: Claims Development Analysis Engine\n")
  cat(strrep("=", 80), "\n\n")
  
  # Create development triangle
  cat("Creating development triangle...\n")
  triangle <- create_development_triangle(claims_data)
  
  # Run Chain Ladder
  cat("Computing Chain Ladder estimates...\n")
  cl_result <- chain_ladder(triangle)
  cat(sprintf("  Chain Ladder Reserve: $%,.2f\n", cl_result$total_reserve))
  
  # Run Bornhuetter-Ferguson if premium available
  if (!is.null(earned_premium)) {
    cat("Computing Bornhuetter-Ferguson estimates...\n")
    bf_result <- bornhuetter_ferguson(triangle, earned_premium)
    cat(sprintf("  BF Reserve: $%,.2f\n", bf_result$total_reserve))
  }
  
  # Run Mack method
  cat("Computing Mack method with variance...\n")
  mack_result <- mack_method(triangle, confidence_level = conf_level)
  cat(sprintf("  Mack Reserve: $%,.2f\n", mack_result$total_reserve))
  cat(sprintf("  Standard Error: $%,.2f\n", mack_result$standard_error))
  cat(sprintf("  Coefficient of Variation: %.2f%%\n", 
              mack_result$coefficient_of_variation * 100))
  
  # Compile results
  results <- list(
    chain_ladder = cl_result,
    mack = mack_result
  )
  
  if (!is.null(earned_premium)) {
    results$bornhuetter_ferguson <- bf_result
  }
  
  cat("\n", strrep("=", 80), "\n")
  
  return(results)
}

# ============================================================================
# 8. EXAMPLE USAGE
# ============================================================================

# Example: Create sample data
if (FALSE) {  # Set to TRUE to run examples
  
  # Sample claims development data
  sample_data <- data.frame(
    AccidentYear = rep(2019:2023, each = 5),
    DevelopmentYear = rep(2019:2023, times = 5),
    Amount = c(
      # 2019
      10000, 15000, 18000, 20000, 21000,
      # 2020
      NA, 12000, 16000, 19000, 20500,
      # 2021
      NA, NA, 14000, 17000, 19000,
      # 2022
      NA, NA, NA, 15000, 18000,
      # 2023
      NA, NA, NA, NA, 16000
    )
  )
  
  # Run analysis
  results <- reserveedge_analysis(sample_data)
  
}
