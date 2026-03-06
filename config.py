#!/usr/bin/env python3
"""
ReserveEdge Configuration Module
System-wide settings and parameters
"""

import os
from pathlib import Path

# ============================================================================
# DATABASE CONFIGURATION
# ============================================================================

DB_TYPE = "sqlite"  # Options: "sqlite", "mssql", "postgresql"
DB_NAME = "reserveedge.db"
DB_PATH = os.path.join(Path(__file__).parent, DB_NAME)

# SQL Server configuration (if using MSSQL)
MSSQL_CONFIG = {
    'server': 'localhost',
    'database': 'ReserveEdge',
    'driver': 'ODBC Driver 17 for SQL Server',
    'trusted_connection': 'yes'
}

# ============================================================================
# CALCULATION METHODS CONFIGURATION
# ============================================================================

METHODS = {
    'CHAIN_LADDER': {
        'name': 'Chain Ladder',
        'tail_factor': 1.005,
        'outlier_detection': True,
        'outlier_threshold': 3.0  # Standard deviations
    },
    'BORNHUETTER_FERGUSON': {
        'name': 'Bornhuetter-Ferguson',
        'credibility': 0.80,  # Weight to actual data (0-1)
        'expected_loss_ratio': 0.70,
        'prior_based': True  # Use earned premium prior
    },
    'MACK': {
        'name': 'Mack Method',
        'confidence_level': 0.75,
        'include_tail': True,
        'n_bootstrap': 1000,  # For variance simulation
        'volatility_threshold': 0.25  # CV threshold for stability
    }
}

# ============================================================================
# RESERVE ADEQUACY TESTING
# ============================================================================

ADEQUACY_TESTING = {
    'min_acceptable_ratio': 0.90,  # Minimum = Prior * ratio
    'max_acceptable_ratio': 1.15,  # Maximum = Prior * ratio
    'confidence_level': 0.90,
    'test_types': ['univariate', 'multivariate', 'bayesian']
}

# ============================================================================
# DATA VALIDATION RULES
# ============================================================================

VALIDATION_RULES = {
    'min_accident_years': 5,
    'min_development_lags': 5,
    'max_outlier_percent': 5,  # % of data treated as outliers
    'data_quality_threshold': 0.85,  # Score 0-1
    'negative_values_allowed': False,
    'missing_data_policy': 'interpolate'  # Options: 'ignore', 'interpolate', 'fail'
}

# ============================================================================
# REPORTING CONFIGURATION
# ============================================================================

REPORTING = {
    'output_formats': ['pdf', 'csv', 'json', 'xlsx'],
    'report_includes': {
        'development_factors': True,
        'ibnr_by_year': True,
        'diagnostics': True,
        'confidence_intervals': True,
        'assumptions': True
    },
    'pdf_template': 'report_template.html',
    'export_directory': 'reports'
}

# ============================================================================
# LOGGING CONFIGURATION
# ============================================================================

LOGGING = {
    'level': 'INFO',  # DEBUG, INFO, WARNING, ERROR, CRITICAL
    'format': '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    'file': 'reserveedge.log',
    'max_file_size': 10 * 1024 * 1024,  # 10 MB
    'backup_count': 5
}

# ============================================================================
# SYSTEM CONFIGURATION
# ============================================================================

SYSTEM = {
    'timezone': 'UTC',
    'date_format': '%Y-%m-%d',
    'currency_default': 'USD',
    'precision_decimals': 2,
    'max_calculation_time': 300,  # seconds
    'cache_results': True,
    'cache_duration': 3600  # seconds
}

# ============================================================================
# R INTEGRATION
# ============================================================================

R_CONFIG = {
    'r_executable': 'R',  # Path to R executable
    'script_path': 'Analysis.R',
    'timeout': 600,  # seconds
    'use_rpy2': True,  # Use rpy2 for direct integration
    'processes': 4  # Parallel processes for calculations
}

# ============================================================================
# PYTHON DEPENDENCIES
# ============================================================================

REQUIRED_PACKAGES = {
    'pandas': '>=1.3.0',
    'numpy': '>=1.21.0',
    'scipy': '>=1.7.0',
    'scikit-learn': '>=0.24.0',
    'sqlalchemy': '>=1.4.0',
    'openpyxl': '>=3.6.0',
    'matplotlib': '>=3.4.0',
    'rpy2': '>=3.4.0'  # Optional for R integration
}

# ============================================================================
# USER INTERFACE
# ============================================================================

UI_CONFIG = {
    'theme': 'dark',  # 'light' or 'dark'
    'language': 'en',  # 'en', 'es', 'fr', 'de'
    'decimal_separator': '.',
    'thousands_separator': ',',
    'show_advanced_options': False
}

# ============================================================================
# SECURITY
# ============================================================================

SECURITY = {
    'enable_encryption': False,
    'encrypt_db_passwords': True,
    'audit_logging': True,
    'audit_retention_days': 90,
    'require_authentication': False,
    'roles': ['viewer', 'analyst', 'admin']
}

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def get_config(section, key=None):
    """
    Retrieve configuration value
    
    Args:
        section: Configuration section name
        key: Optional specific key within section
        
    Returns:
        Configuration value or dictionary
    """
    config = globals().get(section)
    
    if config is None:
        raise ValueError(f"Unknown configuration section: {section}")
    
    if key:
        return config.get(key)
    
    return config


def validate_config():
    """
    Validate configuration for consistency
    
    Returns:
        Tuple (is_valid, issues)
    """
    issues = []
    
    # Check method configuration
    for method, config in METHODS.items():
        if 'name' not in config:
            issues.append(f"Method {method} missing 'name' configuration")
    
    # Check adequacy thresholds
    if ADEQUACY_TESTING['min_acceptable_ratio'] >= ADEQUACY_TESTING['max_acceptable_ratio']:
        issues.append("Adequacy ratio thresholds invalid")
    
    # Check validation rules
    if VALIDATION_RULES['min_accident_years'] < 3:
        issues.append("Minimum accident years too low (< 3)")
    
    return len(issues) == 0, issues


if __name__ == "__main__":
    # Test configuration
    is_valid, issues = validate_config()
    
    if is_valid:
        print("✓ Configuration is valid")
    else:
        print("✗ Configuration issues found:")
        for issue in issues:
            print(f"  - {issue}")
