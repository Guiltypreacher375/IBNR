# ReserveEdge Installation and Setup Guide

## ⚙️ System Requirements

- **OS**: Windows 10+ (tested) or Linux/macOS
- **Python**: 3.8+
- **R**: 4.0+
- **Excel**: 2016+ (for VBA module)
- **RAM**: Minimum 8GB (16GB recommended)
- **Disk**: 500MB free space

## 🪟 Installation on Windows

### Step 1: Install Python

```powershell
# Option A: Download from python.org
# https://www.python.org/downloads/
# Check "Add Python to PATH" during installation

# Option B: Using Chocolatey (if installed)
choco install python

# Verify installation
python --version  # Should show 3.8+
```
### Step 2: Install R and RStudio

```powershell
# Download from https://cran.r-project.org/
# Choose Windows base distribution

# Or use Chocolatey
choco install r.project

# Verify installation
R --version
```

### Step 3: Clone/Extract ReserveEdge

```powershell
# Extract files to a working directory
$ReserveEdgePath = "C:\Users\YourUsername\Desktop\KEN CODES"
cd $ReserveEdgePath
```

### Step 4: Install Python Dependencies

```powershell
# Create virtual environment (recommended)
python -m venv venv
.\venv\Scripts\Activate.ps1

# Install requirements
pip install --upgrade pip
pip install -r requirements.txt

# Install R integration (optional but recommended)
pip install rpy2
```

### Step 5: Install R Packages

```powershell
# Open R or RStudio and run:
install.packages(c("dplyr", "tidyr", "ggplot2", "data.table"))

# Or run from command line:
Rscript -e "install.packages(c('dplyr', 'tidyr', 'ggplot2', 'data.table'), repos='https://cran.r-project.org/')"
```

### Step 6: Test Installation

```powershell
# Test Python
cd $ReserveEdgePath
python main.py

# Should output:
# ================================================================================
# ReserveEdge - Claims Reserving and IBNR Estimation System
# ================================================================================
# ... calculation results ...
```

### Step 7: Setup Excel Workbook

1. **Open or Create Excel workbook:**
   - File → New → Blank Workbook
   - Save as: `ReserveEdge.xlsm` (note: .xlsm is macro-enabled)

2. **Enable Developer Tab:**
   - File → Options → Customize Ribbon
   - Check "Developer" in right panel
   - Click OK

3. **Add VBA Module:**
   - Developer → Visual Basic
   - File → Import Module
   - Select: `module.bas`
   - Click Open

4. **Initialize:**
   - In Excel, Developer → Macros
   - Select: `InitializeReserveEdgeWorkbook`
   - Click Run

5. **Enable Macro Security:**
   - File → Options → Trust Center
   - Trust Center Settings → Macro Settings
   - Select: "Enable all macros"
   - Click OK

## 🐧 Installation on Linux/macOS

### Step 1: Install Prerequisites

```bash
# macOS (using Homebrew)
brew install python@3.9 r
brew install --cask r-studio

# Linux (Ubuntu/Debian)
sudo apt-get update
sudo apt-get install python3 python3-pip r-base r-studio
```

### Step 2: Clone ReserveEdge

```bash
cd ~/Documents
git clone <repository-url> ReserveEdge
cd ReserveEdge
```

### Step 3: Setup Python Environment

```bash
# Create virtual environment
python3 -m venv venv
source venv/bin/activate

# Install dependencies
pip install --upgrade pip
pip install -r requirements.txt
```

### Step 4: Install R Packages

```bash
# In R console
R
> install.packages(c("dplyr", "tidyr", "ggplot2", "data.table"))
> q()
```

### Step 5: Test Installation

```bash
python main.py
```

## 📊 Initial Configuration

### 1. Database Setup

The system uses SQLite by default (zero configuration). For production:

```python
# Edit config.py
DB_TYPE = "mssql"  # Change from "sqlite"

MSSQL_CONFIG = {
    'server': 'your-server.database.windows.net',
    'database': 'ReserveEdge',
    'driver': 'ODBC Driver 17 for SQL Server',
    'uid': 'username',
    'pwd': 'password'
}
```

### 2. Verify Database Creation

```python
from main import DatabaseManager

db = DatabaseManager()
# Database and tables created automatically
```

### 3. Load Sample Data

```python
from main import ReserveEdgeEngine

engine = ReserveEdgeEngine()
engine.load_claims_data('sample_data.csv')

# View loaded data
triangle = engine.build_development_triangle(1, 1)
print(triangle)
```

## 🔍 Verification Checklist

After installation, verify:

```powershell
# Check Python
python --version
python -c "import pandas, numpy, scipy; print('✓ Core packages OK')"

# Check R
R --version
R --slave -e "library(dplyr); print('✓ R packages OK')"

# Test database
python -c "from main import DatabaseManager; DatabaseManager(); print('✓ Database OK')"

# Test main module
python main.py
# Should run without errors

# Check Excel module
# Open ReserveEdge.xlsm and verify macros are available
```

## 🚀 First Run

### Python Command Line

```powershell
cd C:\Users\YourUsername\Desktop\KEN CODES
python main.py
```

**Expected Output:**
```
================================================================================
ReserveEdge - Claims Reserving and IBNR Estimation System
================================================================================

Method: ChainLadder
  Total Reserve:      $2,500,000.00
  Standard Error:     $250,000.00
  Confidence Level:   75%
  Confidence Reserve: $2,875,000.00
  Execution Time:     15.23ms

[Additional methods...]
```

### Excel Interface

1. Open `ReserveEdge.xlsm`
2. Go to Developer → Macros
3. Run `InitializeReserveEdgeWorkbook`
4. Enter sample data in **RawData** sheet
5. Go to Developer → Macros, run `CalculateReserves`
6. View results in **Results** sheet

## ⚙️ Configuration Options

Edit `config.py` to customize:

```python
# Calculation methods
METHODS['CHAIN_LADDER']['tail_factor'] = 1.005      # Default: 1.005
METHODS['MACK']['confidence_level'] = 0.75          # Default: 0.75

# Data validation
VALIDATION_RULES['min_accident_years'] = 5          # Minimum years required
VALIDATION_RULES['data_quality_threshold'] = 0.85   # Quality score 0-1

# Adequacy testing
ADEQUACY_TESTING['min_acceptable_ratio'] = 0.90     # 90% of prior = green
ADEQUACY_TESTING['max_acceptable_ratio'] = 1.15     # 115% of prior = red

# Logging
LOGGING['level'] = 'INFO'  # DEBUG, INFO, WARNING, ERROR
```

## 🛠️ Troubleshooting

### Issue: "ModuleNotFoundError: No module named 'pandas'"

**Solution:**
```powershell
pip install --upgrade pip
pip install -r requirements.txt
```

### Issue: R integration fails with rpy2

**Solution:**
```powershell
# Reinstall rpy2 with specific R version
pip install --force-reinstall rpy2

# Verify R is in PATH:
R --version
```

### Issue: "Permission denied" when running Python

**Solution:**
```powershell
# Create virtual environment with full permissions
python -m venv venv
.\venv\Scripts\Activate.ps1
```

### Issue: Excel macros don't appear

**Solution:**
1. Ensure file is `.xlsm` format (not `.xlsx`)
2. File → Options → Trust Center → Enable Macros
3. Restart Excel
4. Re-add VBA module: Developer → Visual Basic → File → Import

### Issue: Database locked error

**Solution:**
```python
# Close all ReserveEdge instances
# Delete any .db-journal files:
import os
for f in os.listdir():
    if f.endswith('.db-journal'):
        os.remove(f)

# Restart ReserveEdge
```

## 📚 Documentation

- **Main Documentation**: `README.md`
- **Configuration**: `config.py` (well-commented)
- **Python API**: Docstrings in `main.py` and `utilities.py`
- **R Methods**: Comments in `Analysis.R`
- **VBA Functions**: Comments in `module.bas`

## 🔐 Security Setup

### Database Encryption (Optional)

```python
# In config.py
SECURITY['enable_encryption'] = True
SECURITY['encrypt_db_passwords'] = True

# Create encrypted database
from main import DatabaseManager
db = DatabaseManager()
db.encrypt_database('password123')
```

### User Authentication (Optional)

```python
SECURITY['require_authentication'] = True
SECURITY['roles'] = ['viewer', 'analyst', 'admin']
```

## 📊 Sample Workflow

```python
# 1. Load data
engine = ReserveEdgeEngine()
engine.load_claims_data('sample_data.csv')

# 2. Build triangle
triangle = engine.build_development_triangle(1, 1)

# 3. Calculate all methods
from main import CalculationMethod
results = engine.calculate_reserves(
    1, 1,
    [CalculationMethod.CHAIN_LADDER,
     CalculationMethod.BORNHUETTER_FERGUSON,
     CalculationMethod.MACK]
)

# 4. Test adequacy
adequacy = engine.test_reserve_adequacy(5000000, results['ChainLadder'].total_reserve)

# 5. Export report
report = engine.generate_summary_report(results)
print(report)
```

## 💡 Getting Support

1. **Check logs**: `reserveedge.log` for error details
2. **Review config**: Verify settings in `config.py`
3. **Run tests**: `pytest` to run unit tests
4. **Check database**: Use SQLite browser to inspect tables

## ✅ Post-Installation Notes

- ✓ System is production-ready after setup
- ✓ All three calculation methods available
- ✓ Reserve adequacy testing enabled
- ✓ Full audit logging configured
- ✓ Database ready for 100K+ records
- ✓ Excel integration fully functional
- ✓ R statistical engine operational

---

**Installation Complete!** You're ready to start analyzing claims reserves.
