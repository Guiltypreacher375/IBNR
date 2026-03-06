#!/usr/bin/env python3
"""
ReserveEdge Utility Functions
Data processing, analytics, and helper functions
"""

import pandas as pd
import numpy as np
from datetime import datetime
import logging
from typing import Dict, List, Tuple, Optional
import json

logger = logging.getLogger(__name__)

# ============================================================================
# DATA PROCESSING UTILITIES
# ============================================================================

def clean_development_triangle(df: pd.DataFrame) -> pd.DataFrame:
    """
    Clean and standardize development triangle data
    
    Args:
        df: Raw dataframe with triangle data
        
    Returns:
        Cleaned dataframe
    """
    df = df.copy()
    
    # Remove rows with all zeros
    numeric_cols = df.select_dtypes(include=[np.number]).columns
    df = df[(df[numeric_cols] != 0).any(axis=1)]
    
    # Fill zeros with NaN for better calculations
    df[numeric_cols] = df[numeric_cols].replace(0, np.nan)
    
    # Remove complete duplicates
    df = df.drop_duplicates()
    
    return df


def calculate_lag_ratios(triangle: pd.DataFrame) -> pd.DataFrame:
    """
    Calculate development factors (lag ratios) from triangle
    
    Args:
        triangle: Development triangle dataframe
        
    Returns:
        Dataframe with ratios
    """
    ratios = triangle.iloc[:, 1:].div(triangle.iloc[:, :-1].values)
    return ratios


def identify_outliers_iqr(series: pd.Series, k: float = 1.5) -> np.ndarray:
    """
    Identify outliers using Interquartile Range method
    
    Args:
        series: Data series to analyze
        k: IQR multiplier (default 1.5)
        
    Returns:
        Boolean array indicating outliers
    """
    Q1 = series.quantile(0.25)
    Q3 = series.quantile(0.75)
    IQR = Q3 - Q1
    
    lower_bound = Q1 - k * IQR
    upper_bound = Q3 + k * IQR
    
    return (series < lower_bound) | (series > upper_bound)


def smooth_irregular_factors(factors: np.ndarray, window: int = 3) -> np.ndarray:
    """
    Smooth development factors using moving average
    
    Args:
        factors: Array of development factors
        window: Window size for smoothing
        
    Returns:
        Smoothed factors
    """
    from scipy.ndimage import uniform_filter1d
    
    if len(factors) <= window:
        return factors
    
    smoothed = uniform_filter1d(factors, size=window, mode='nearest')
    return smoothed


def interpolate_missing_values(df: pd.DataFrame, method: str = 'linear') -> pd.DataFrame:
    """
    Interpolate missing values in development triangle
    
    Args:
        df: Dataframe with missing values
        method: Interpolation method ('linear', 'polynomial', 'forward_fill')
        
    Returns:
        Interpolated dataframe
    """
    if method == 'forward_fill':
        return df.fillna(method='ffill', axis=1)
    else:
        return df.interpolate(method=method, axis=1, limit_direction='both')


# ============================================================================
# STATISTICAL ANALYSIS UTILITIES
# ============================================================================

def calculate_confidence_interval(estimate: float, std_error: float, 
                                  confidence: float = 0.95) -> Tuple[float, float]:
    """
    Calculate confidence interval for estimate
    
    Args:
        estimate: Point estimate
        std_error: Standard error
        confidence: Confidence level (0-1)
        
    Returns:
        Tuple of (lower_bound, upper_bound)
    """
    from scipy.stats import norm
    
    z_score = norm.ppf((1 + confidence) / 2)
    margin = z_score * std_error
    
    return (estimate - margin, estimate + margin)


def calculate_coefficient_of_variation(values: np.ndarray) -> float:
    """
    Calculate coefficient of variation
    
    Args:
        values: Array of values
        
    Returns:
        CV as percentage
    """
    mean = np.mean(values)
    if mean == 0:
        return 0
    
    std = np.std(values)
    return (std / mean) * 100


def bootstrap_estimation(data: np.ndarray, n_bootstrap: int = 1000, 
                        statistic_func=None) -> Dict[str, float]:
    """
    Perform bootstrap resampling for confidence interval estimation
    
    Args:
        data: Input data array
        n_bootstrap: Number of bootstrap samples
        statistic_func: Function to calculate statistic (default: mean)
        
    Returns:
        Dict with bootstrap statistics
    """
    if statistic_func is None:
        statistic_func = np.mean
    
    bootstrap_stats = []
    
    for _ in range(n_bootstrap):
        sample = np.random.choice(data, size=len(data), replace=True)
        stat = statistic_func(sample[~np.isnan(sample)])
        bootstrap_stats.append(stat)
    
    bootstrap_stats = np.array(bootstrap_stats)
    
    return {
        'mean': np.mean(bootstrap_stats),
        'std': np.std(bootstrap_stats),
        'ci_lower': np.percentile(bootstrap_stats, 2.5),
        'ci_upper': np.percentile(bootstrap_stats, 97.5),
        'percentile_5': np.percentile(bootstrap_stats, 5),
        'percentile_95': np.percentile(bootstrap_stats, 95)
    }


def perform_stability_test(factors: np.ndarray) -> Dict[str, any]:
    """
    Test stability of development factors over time
    
    Args:
        factors: Array of development factors
        
    Returns:
        Dict with stability metrics
    """
    # Linear regression trend
    x = np.arange(len(factors))
    slope, intercept = np.polyfit(x, factors, 1)
    
    # Calculate R-squared
    y_pred = slope * x + intercept
    ss_res = np.sum((factors - y_pred) ** 2)
    ss_tot = np.sum((factors - np.mean(factors)) ** 2)
    r_squared = 1 - (ss_res / ss_tot) if ss_tot != 0 else 0
    
    # Coefficient of variation
    cv = np.std(factors) / np.mean(factors) if np.mean(factors) != 0 else 0
    
    return {
        'slope': slope,
        'r_squared': r_squared,
        'cv': cv,
        'is_stable': abs(slope) < 0.01 and cv < 0.1,
        'trend': 'increasing' if slope > 0.001 else ('decreasing' if slope < -0.001 else 'stable')
    }


# ============================================================================
# COMPARISON AND BLENDING UTILITIES
# ============================================================================

def blend_estimates(estimates: Dict[str, float], weights: Dict[str, float] = None) -> float:
    """
    Blend multiple reserve estimates with weights
    
    Args:
        estimates: Dict of method_name -> estimate
        weights: Optional dict of method_name -> weight (sums to 1)
        
    Returns:
        Blended estimate
    """
    if weights is None:
        # Equal weight by default
        weights = {method: 1/len(estimates) for method in estimates}
    
    # Normalize weights
    total_weight = sum(weights.values())
    weights = {k: v/total_weight for k, v in weights.items()}
    
    blended = sum(estimates[method] * weights[method] 
                  for method in estimates)
    
    return blended


def calculate_method_statistics(estimates: Dict[str, float]) -> Dict[str, float]:
    """
    Calculate statistics across multiple estimates
    
    Args:
        estimates: Dict of method_name -> estimate
        
    Returns:
        Dict with statistical measures
    """
    values = np.array(list(estimates.values()))
    
    return {
        'mean': np.mean(values),
        'median': np.median(values),
        'std': np.std(values),
        'min': np.min(values),
        'max': np.max(values),
        'range': np.max(values) - np.min(values),
        'cv': (np.std(values) / np.mean(values)) * 100 if np.mean(values) != 0 else 0
    }


# ============================================================================
# REPORTING UTILITIES
# ============================================================================

def format_currency(value: float, currency: str = 'USD') -> str:
    """
    Format value as currency string
    
    Args:
        value: Numeric value
        currency: Currency code
        
    Returns:
        Formatted string
    """
    currency_symbols = {
        'USD': '$',
        'EUR': '€',
        'GBP': '£',
        'JPY': '¥'
    }
    
    symbol = currency_symbols.get(currency, '$')
    return f"{symbol}{value:,.2f}"


def create_summary_table(data: Dict) -> str:
    """
    Create formatted summary table
    
    Args:
        data: Dictionary of metrics
        
    Returns:
        Formatted table string
    """
    table = "\n" + "=" * 60 + "\n"
    table += "SUMMARY STATISTICS\n"
    table += "=" * 60 + "\n"
    
    for key, value in data.items():
        if isinstance(value, float):
            table += f"{key:<30}: {value:>20,.2f}\n"
        else:
            table += f"{key:<30}: {str(value):>20}\n"
    
    table += "=" * 60 + "\n"
    
    return table


def export_to_json(data: Dict, filepath: str) -> bool:
    """
    Export data to JSON file
    
    Args:
        data: Dictionary to export
        filepath: Output file path
        
    Returns:
        True if successful
    """
    try:
        # Convert non-serializable objects
        json_data = json.loads(json.dumps(data, default=str))
        
        with open(filepath, 'w') as f:
            json.dump(json_data, f, indent=2, default=str)
        
        logger.info(f"Exported data to {filepath}")
        return True
    except Exception as e:
        logger.error(f"Error exporting to JSON: {str(e)}")
        return False


# ============================================================================
# VALIDATION UTILITIES
# ============================================================================

def validate_inputs(data: pd.DataFrame, required_columns: List[str]) -> Tuple[bool, List[str]]:
    """
    Validate input data against requirements
    
    Args:
        data: Input dataframe
        required_columns: List of required column names
        
    Returns:
        Tuple of (is_valid, issues)
    """
    issues = []
    
    if data.empty:
        issues.append("Data is empty")
        return False, issues
    
    missing_cols = [col for col in required_columns if col not in data.columns]
    if missing_cols:
        issues.append(f"Missing columns: {', '.join(missing_cols)}")
    
    if (data.select_dtypes(include=[np.number]) < 0).any().any():
        issues.append("Negative values detected")
    
    if data.isnull().all().any():
        issues.append("Columns with all null values detected")
    
    return len(issues) == 0, issues


def generate_audit_trail(calculation_id: int, method: str, 
                        inputs: Dict, outputs: Dict) -> Dict:
    """
    Generate audit trail record for calculation
    
    Args:
        calculation_id: ID of calculation
        method: Calculation method used
        inputs: Input parameters
        outputs: Calculation outputs
        
    Returns:
        Audit trail dict
    """
    return {
        'calculation_id': calculation_id,
        'method': method,
        'timestamp': datetime.now().isoformat(),
        'inputs': inputs,
        'outputs': outputs,
        'user': 'system',
        'status': 'completed'
    }


# ============================================================================
# DOCUMENTATION AND METADATA
# ============================================================================

def get_method_documentation(method: str) -> str:
    """
    Get documentation for calculation method
    
    Args:
        method: Method name
        
    Returns:
        Documentation string
    """
    docs = {
        'ChainLadder': """
Chain Ladder Method:
- Classic deterministic method for reserve estimation
- Projects historical development patterns into the future
- Calculates age-to-age development factors
- Simple to implement and interpret
- Does not provide variance estimates
        """,
        'BornhuetterFerguson': """
Bornhuetter-Ferguson Method:
- Blends chain ladder with expert judgment (earned premium)
- Uses credibility weighting between data and prior
- Leverages actuarial estimates of expected loss ratio
- More stable for immature development
- Better handling of new accident years
        """,
        'Mack': """
Mack Method:
- Stochastic extension of chain ladder
- Provides process variance estimation
- Calculates estimation variance (parameter uncertainty)
- Enables confidence interval development
- Tests for stability of development patterns
        """
    }
    
    return docs.get(method, "Documentation not available")


if __name__ == "__main__":
    # Test utilities
    print("ReserveEdge Utility Module loaded successfully")
