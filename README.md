# ReserveEdge: Claims Reserving and IBNR Estimation System

A comprehensive, production-grade system for automating claims development triangles, IBNR (Incurred But Not Reported) calculations, and reserve adequacy testing for non-life actuaries.

## 🎯 Overview

ReserveEdge is a multi-language system designed to streamline the claims reserving process using industry-standard actuarial methods:

- **Chain Ladder**: Classic deterministic method for ultimate estimation
- **Bornhuetter-Ferguson**: Blends data with expert judgment through earned premium  
- **Mack Method**: Stochastic approach with process and estimation variance

## 📋 System Architecture

```
ReserveEdge
├── SQL (database.sql)          - Database schema and data storage
├── Python (main.py)            - Orchestration and main engine
├── R (Analysis.R)              - Actuarial calculations and methods
├── VBA (module.bas)            - Excel integration and UI
├── Configuration (config.py)   - System parameters and settings
└── Utilities (utilities.py)    - Helper functions and analytics
```

## 🛠️ Components

### 1. SQL Database (`database.sql`)

**Tables:**
- `ClaimsData` - Raw claims information
- `ClaimsDevelopmentTriangle` - Formatted triangles
- `ReserveCalculation` - Reserve estimate results
- `IBNREstimate` - IBNR by accident year
- `DevelopmentFactors` - Calculated factors
- `MackDiagnostics` - Variance metrics
- `ReserveAdequacyTest` - Adequacy testing results
- `AuditLog` - System audit trail

**Supported Databases:**
- SQLite (included, default)
- SQL Server
- PostgreSQL

### 2. Python Engine (`main.py`)

**Main Classes:**

```python
# Database management
DatabaseManager          # Connection pooling, queries, inserts

# Data validation
DataValidator           # Triangle structure, outlier detection, quality scoring

# R Interface
RInterface             # Call R methods, manage calculations

# Main orchestration
ReserveEdgeEngine      # Coordinates entire workflow
```

**Key Methods:**
- `load_claims_data()` - Import CSV data
- `build_development_triangle()` - Construct triangle
- `calculate_reserves()` - Run all methods
- `test_reserve_adequacy()` - Statistical tests
- `generate_summary_report()` - Output reports

### 3. R Methods (`Analysis.R`)

**Triangle Utilities:**
```r
create_development_triangle()  # Build triangle from raw data
validate_triangle()            # Check data quality
calculate_development_factors() # Age-to-age factors
```

**Calculation Methods:**

```r
# Chain Ladder
chain_ladder(triangle, tail_factor=1.005)

# Bornhuetter-Ferguson  
bornhuetter_ferguson(triangle, earned_premium, expected_loss_ratio, credibility)

# Mack Method
mack_method(triangle, confidence_level=0.75, n_simulations=1000)
```

**Diagnostics:**
```r
test_reserve_adequacy()        # Statistical hypothesis test
perform_stability_test()       # Factor trend analysis
calculate_confidence_interval() # Generate CI at specified level
```

### 4. Excel Integration (`module.bas`) - VBA

**Workbook Structure:**

| Sheet | Purpose |
|-------|---------|
| **RawData** | Input claims data |
| **Results** | Reserve calculation outputs |
| **Diagnostics** | Method diagnostics and stability metrics |
| **Dashboard** | Executive summary |
| **Configuration** | System parameters |

**Key Procedures:**

```vba
' Initialization
InitializeReserveEdgeWorkbook()     ' Setup workbook structure

' Data Processing
ValidateInputData()                 ' Check data quality
BuildDevelopmentTriangle()          ' Create triangle

' Calculations
CalculateReserves()                 ' Run all 3 methods
TestReserveAdequacy()               ' Adequacy test

' Reporting
ExportResultsToPDF()                ' Generate PDF report
ExportToCSV()                       ' Export for R processing
CreateDashboard()                   ' Build summary dashboard
```

## 🚀 Quick Start

### Setup (Windows)

1. **Install R:**
   ```powershell
   # Download from https://cran.r-project.org/
   # Or use Chocolatey:
   choco install r.project r.studio
   ```

2. **Install Python packages:**
   ```bash
   pip install -r requirements.txt
   ```

3. **Initialize system:**
   ```bash
   python main.py
   ```

4. **Enable VBA in Excel:**
   - Open Excel workbook
   - File → Options → Trust Center → Enable macros
   - Run `InitializeReserveEdgeWorkbook()` in VBA editor

### Basic Workflow

#### Step 1: Prepare Data
```python
import pandas as pd
from main import ReserveEdgeEngine

# Create sample claims data
claims_data = pd.read_csv('claims_data.csv')

# Initialize engine
engine = ReserveEdgeEngine()

# Load data
engine.load_claims_data('claims_data.csv')
```

#### Step 2: Build Triangle
```python
# Build development triangle
triangle = engine.build_development_triangle(
    company_id=1,
    lob_id=1
)

print(triangle)
```

#### Step 3: Calculate Reserves
```python
from main import CalculationMethod

# Run calculations
results = engine.calculate_reserves(
    company_id=1,
    lob_id=1,
    methods=[
        CalculationMethod.CHAIN_LADDER,
        CalculationMethod.BORNHUETTER_FERGUSON,
        CalculationMethod.MACK
    ]
)

# Display results
for method, result in results.items():
    print(f"{method}: ${result.total_reserve:,.2f}")
    print(f"  Std Error: ${result.standard_error:,.2f}")
```

#### Step 4: Test Adequacy
```python
# Compare to prior reserve
prior_reserve = 5000000
adequacy = engine.test_reserve_adequacy(
    prior_reserve,
    results['ChainLadder'].total_reserve
)

print(adequacy['recommendation'])
```

#### Step 5: Generate Reports
```python
# Create PDF report
report = engine.generate_summary_report(results)
print(report)
```

### Excel Usage

1. **Open workbook** and enable macros
2. **Enter claims data** in RawData sheet
3. **Click "Validate Data"** to check quality
4. **Click "Calculate Reserves"** to run all methods
5. **View Results** sheet for estimates
6. **Click "Test Adequacy"** to compare to prior
7. **Export Report** to PDF

## 📊 Data Format

### Input Data (CSV)

```csv
AccidentYear,DevelopmentYear,IncurredLoss,PaidLoss,ClaimCount,Currency
2020,2020,1000000,500000,100,USD
2020,2021,1200000,800000,100,USD
2020,2022,1250000,950000,100,USD
2021,2021,950000,400000,80,USD
```

### Development Triangle

```
        Dev2020  Dev2021  Dev2022
Acc2020  1.0M     1.2M     1.25M
Acc2021   0.95M   1.15M     1.22M
Acc2022   1.1M    1.35M       NaN
```

## 🔧 Configuration

Edit `config.py` to customize:

```python
# Method-specific settings
METHODS = {
    'CHAIN_LADDER': {
        'tail_factor': 1.005,
        'outlier_detection': True,
    },
    'BORNHUETTER_FERGUSON': {
        'credibility': 0.80,
        'expected_loss_ratio': 0.70,
    },
    'MACK': {
        'confidence_level': 0.75,
        'include_tail': True,
    }
}

# Validation rules
VALIDATION_RULES = {
    'min_accident_years': 5,
    'min_development_lags': 5,
    'data_quality_threshold': 0.85,
}

# Adequacy test thresholds
ADEQUACY_TESTING = {
    'min_acceptable_ratio': 0.90,
    'max_acceptable_ratio': 1.15,
    'confidence_level': 0.90,
}
```

## 📈 Calculation Methods

### Chain Ladder

**Formula:**
```
U[i] = C[i,n] × Σ(D[j]) for j in development lags
```

Where:
- U[i] = Ultimate loss for accident year i
- C[i,n] = Latest cumulative loss
- D[j] = Development factor j

**Standard Error:** Simplified Mack approximation

### Bornhuetter-Ferguson

**Formula:**
```
BF_Ultimate = α × CL_Ultimate + (1-α) × Prior_Ultimate
Prior_Ultimate = Earned_Premium × Expected_Loss_Ratio
```

Where:
- α = Credibility weight (0-1)
- CL_Ultimate = Chain ladder estimate
- Prior_Ultimate = Exposed-exposure based estimate

### Mack Method

**Components:**
1. **Development Factors**: Volume-weighted
2. **Process Variance**: Future claims variation
3. **Estimation Variance**: Parameter uncertainty
4. **Total Variance**: Combined for CI construction

**Stability Test:**
- CV < 25% considered stable
- Flags volatility in development patterns

## 🧪 Testing Reserve Adequacy

**Null Hypothesis:** Current reserves are adequate

**Test:**
```
H₀: Estimated_Reserve ≥ Prior_Reserve × 0.90

If p-value < 0.05: Reject - consider reserving increase
If p-value ≥ 0.05: Accept - reserves appear adequate
```

**Output Categories:**
- 🟢 **Green**: Adequately reserved, no action needed
- 🟡 **Yellow**: Slightly understated, monitor    
- 🔴 **Red**: Inadequate, increase recommended

## 📁 File Structure

```
ReserveEdge/
├── database.sql              # SQL schema
├── main.py                   # Python orchestration
├── Analysis.R                # R methods
├── module.bas                # VBA/Excel
├── config.py                 # Configuration
├── utilities.py              # Helper functions
├── requirements.txt          # Python dependencies
├── sample_data.csv           # Example claims data
├── README.md                 # This file
└── reports/                  # Output directory
    ├── *.pdf                # Generated PDFs
    ├── *.csv                # Exported data
    └── *.json               # Analysis results
```

## 📦 Dependencies

### Python
```
pandas>=1.3.0
numpy>=1.21.0
scipy>=1.7.0
scikit-learn>=0.24.0
sqlalchemy>=1.4.0
openpyxl>=3.6.0
matplotlib>=3.4.0
rpy2>=3.4.0  # For R integration
```

### R
```r
dplyr              # Data manipulation
tidyr              # Data reshaping
ggplot2            # Visualization
data.table         # Fast data operations
StMoMo             # Stochastic mortality models
```

### Excel
- VBA 7.0+
- Scripting.FileSystemObject

## 🔐 Security & Audit

- **Audit Logging**: All calculations recorded
- **Data Validation**: Input validation before processing
- **Error Handling**: Comprehensive error management
- **Encryption**: Optional database encryption (config)
- **Role-Based Access**: Viewer, Analyst, Admin

## 📝 Example Scenarios

### Scenario 1: Standard Quarterly Analysis

```python
# Load latest data
engine = ReserveEdgeEngine()
engine.load_claims_data('q4_2024_claims.csv')

# Calculate reserves
results = engine.calculate_reserves(1, 1, 
    [CalculationMethod.CHAIN_LADDER, CalculationMethod.MACK])

# Blend estimates
blended = (results['ChainLadder'].total_reserve * 0.4 + 
          results['Mack'].total_reserve * 0.6)

# Test adequacy
current_reserve = 15000000
adequacy = engine.test_reserve_adequacy(current_reserve, blended)

if adequacy['is_adequate']:
    print(f"Reserves OK. Consider releasing ${blended - current_reserve:,.0f}")
```

### Scenario 2: LOB Comparison

```python
# Compare reserves across lines of business
lobs = [1, 2, 3]  # Motor, Property, Liability

for lob_id in lobs:
    results = engine.calculate_reserves(1, lob_id, 
        [CalculationMethod.CHAIN_LADDER])
    
    print(f"LOB {lob_id}: ${results['ChainLadder'].total_reserve:,.0f}")
```

### Scenario 3: Sensitivity Analysis

```python
# Test sensitivity to tail factor
tail_factors = [1.000, 1.005, 1.010, 1.015]
reserves_by_tail = {}

for tf in tail_factors:
    config.METHODS['CHAIN_LADDER']['tail_factor'] = tf
    results = engine.calculate_reserves(1, 1, 
        [CalculationMethod.CHAIN_LADDER])
    reserves_by_tail[tf] = results['ChainLadder'].total_reserve

# Display sensitivity
for tf, reserve in reserves_by_tail.items():
    print(f"Tail={tf}: ${reserve:,.0f}")
```

## 🐛 Troubleshooting

### No data shows in results
- Verify data loaded: `ValidateInputData()`
- Check claims data format matches schema
- Ensure AccidentYear < DevelopmentYear

### R integration fails
- Verify R installed: `R --version` in terminal
- Install rpy2: `pip install rpy2`
- Check R_CONFIG in config.py

### Excel macros won't run
- Enable macros: File → Trust Center → Macro Settings
- Check VBA references: Tools → References
- Restart Excel after enabling

### Database locked error
- Close other ReserveEdge instances
- Delete `.db-journal` files if present
- Restart application

## 📚 References

- Mack, T. (1993). "Distribution-free calculation of the standard error of chain ladder reserve estimates"
- Bornhuetter, R. L., & Ferguson, R. E. (1972). "The Actuary and IBNR"
- Murphy, D. M. (2007). "Chain Ladder Reserve Uncertainty"

## 👥 Support

For issues or questions:
1. Check README.md and inline documentation
2. Review configuration settings in config.py
3. Check system logs: `reserveedge.log`
4. Examine SQL queries in database.sql

## 📄 License

Proprietary - For authorized use only

## 🔄 Version History

### v1.0.0 (Current)
- ✓ Chain Ladder implementation
- ✓ Bornhuetter-Ferguson blending
- ✓ Mack method with variance
- ✓ Reserve adequacy testing
- ✓ Excel integration
- ✓ Full database schema
- ✓ Comprehensive documentation

---

**ReserveEdge** - Professional Claims Reserving for Modern Actuaries
