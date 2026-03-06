-- ============================================================================
-- ReserveEdge: Claims Reserving and IBNR Estimation System
-- Database Schema: SQL Server / SQLite Compatible
-- ============================================================================

-- ============================================================================
-- 1. MASTER CONFIGURATION TABLES
-- ============================================================================

CREATE TABLE IF NOT EXISTS Company (
    CompanyID INTEGER PRIMARY KEY,
    CompanyName VARCHAR(255) NOT NULL,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    LastModified DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS LobMaster (
    LobID INTEGER PRIMARY KEY,
    LobName VARCHAR(100) NOT NULL UNIQUE,
    LobDescription TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS CurrencyMaster (
    CurrencyID INTEGER PRIMARY KEY,
    CurrencyCode VARCHAR(3) NOT NULL UNIQUE,
    CurrencyName VARCHAR(100) NOT NULL,
    ExchangeRate DECIMAL(18,6) DEFAULT 1.0
);

-- ============================================================================
-- 2. CORE CLAIMS DATA TABLES
-- ============================================================================

CREATE TABLE IF NOT EXISTS ClaimsData (
    ClaimID INTEGER PRIMARY KEY,
    CompanyID INTEGER NOT NULL,
    LobID INTEGER NOT NULL,
    CurrencyID INTEGER NOT NULL,
    AccidentYear INTEGER NOT NULL,
    DevelopmentYear INTEGER NOT NULL,
    AccidentQuarter INTEGER,
    IncurredLoss DECIMAL(18,2),
    PaidLoss DECIMAL(18,2),
    ClaimCount INTEGER,
    RecoveryAmount DECIMAL(18,2),
    DataQualityScore DECIMAL(5,2),
    SourceSystem VARCHAR(100),
    LoadDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    LastModified DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (CompanyID) REFERENCES Company(CompanyID),
    FOREIGN KEY (LobID) REFERENCES LobMaster(LobID),
    FOREIGN KEY (CurrencyID) REFERENCES CurrencyMaster(CurrencyID),
    UNIQUE (CompanyID, LobID, AccidentYear, DevelopmentYear)
);

CREATE TABLE IF NOT EXISTS ClaimsDevelopmentTriangle (
    TriangleID INTEGER PRIMARY KEY,
    CompanyID INTEGER NOT NULL,
    LobID INTEGER NOT NULL,
    TriangleType VARCHAR(50), -- 'Incurred', 'Paid', 'Recovery'
    AccidentYear INTEGER NOT NULL,
    DevelopmentLag INTEGER NOT NULL,
    Amount DECIMAL(18,2),
    CalculationDate DATETIME,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (CompanyID) REFERENCES Company(CompanyID),
    FOREIGN KEY (LobID) REFERENCES LobMaster(LobID),
    UNIQUE (CompanyID, LobID, TriangleType, AccidentYear, DevelopmentLag)
);

-- ============================================================================
-- 3. RESERVE CALCULATION TABLES
-- ============================================================================

CREATE TABLE IF NOT EXISTS ReserveCalculation (
    CalculationID INTEGER PRIMARY KEY,
    CompanyID INTEGER NOT NULL,
    LobID INTEGER NOT NULL,
    CalculationDate DATETIME NOT NULL,
    CalculationMethod VARCHAR(100), -- 'ChainLadder', 'BornhuetterFerguson', 'Mack'
    TotalReserve DECIMAL(18,2),
    StandardError DECIMAL(18,2),
    ConfidenceLevel DECIMAL(5,2),
    ConfidenceReserve DECIMAL(18,2),
    Status VARCHAR(50), -- 'Pending', 'Completed', 'Failed'
    ExecutionTime DECIMAL(10,2), -- milliseconds
    CreatedBy VARCHAR(100),
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    LastModified DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (CompanyID) REFERENCES Company(CompanyID),
    FOREIGN KEY (LobID) REFERENCES LobMaster(LobID)
);

CREATE TABLE IF NOT EXISTS IBNREstimate (
    IBNREstimateID INTEGER PRIMARY KEY,
    CalculationID INTEGER NOT NULL,
    AccidentYear INTEGER NOT NULL,
    ChainLadderIBNR DECIMAL(18,2),
    BFIbilityReserve DECIMAL(18,2),
    MackIBNR DECIMAL(18,2),
    AverageIBNR DECIMAL(18,2),
    PercentageOfIncurred DECIMAL(8,4),
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (CalculationID) REFERENCES ReserveCalculation(CalculationID)
);

CREATE TABLE IF NOT EXISTS DevelopmentFactors (
    FactorID INTEGER PRIMARY KEY,
    CalculationID INTEGER NOT NULL,
    DevelopmentLag INTEGER NOT NULL,
    ChainLadderFactor DECIMAL(18,6),
    TailFactor DECIMAL(18,6),
    StandardError DECIMAL(18,6),
    DataPoints INTEGER,
    ExcludedOutliers INTEGER,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (CalculationID) REFERENCES ReserveCalculation(CalculationID)
);

-- ============================================================================
-- 4. ADEQUACY TESTING AND DIAGNOSTICS
-- ============================================================================

CREATE TABLE IF NOT EXISTS ReserveAdequacyTest (
    AdequacyTestID INTEGER PRIMARY KEY,
    CalculationID INTEGER NOT NULL,
    CompanyID INTEGER NOT NULL,
    LobID INTEGER NOT NULL,
    TestDate DATETIME NOT NULL,
    TestType VARCHAR(100), -- 'Univariate', 'Multivariate', 'Bayesian'
    PriorReserve DECIMAL(18,2),
    EstimatedReserve DECIMAL(18,2),
    Variance DECIMAL(18,2),
    PValue DECIMAL(5,4),
    IsAdequate BOOLEAN,
    RecommendationText TEXT,
    CreatedBy VARCHAR(100),
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (CalculationID) REFERENCES ReserveCalculation(CalculationID),
    FOREIGN KEY (CompanyID) REFERENCES Company(CompanyID),
    FOREIGN KEY (LobID) REFERENCES LobMaster(LobID)
);

CREATE TABLE IF NOT EXISTS MackDiagnostics (
    DiagnosticID INTEGER PRIMARY KEY,
    CalculationID INTEGER NOT NULL,
    ProcessVariance DECIMAL(18,2),
    EstimationVariance DECIMAL(18,2),
    TotalVariance DECIMAL(18,2),
    CoefficientOfVariation DECIMAL(8,4),
    IsStable BOOLEAN,
    Notes TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (CalculationID) REFERENCES ReserveCalculation(CalculationID)
);

-- ============================================================================
-- 5. AUDIT AND LOGGING
-- ============================================================================

CREATE TABLE IF NOT EXISTS AuditLog (
    AuditLogID INTEGER PRIMARY KEY,
    CalculationID INTEGER,
    Action VARCHAR(100),
    UserID VARCHAR(100),
    OldValue TEXT,
    NewValue TEXT,
    Timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
    IPAddress VARCHAR(45),
    Description TEXT
);

CREATE TABLE IF NOT EXISTS ErrorLog (
    ErrorLogID INTEGER PRIMARY KEY,
    CalculationID INTEGER,
    ErrorCode VARCHAR(50),
    ErrorMessage TEXT,
    StackTrace TEXT,
    Timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
    Resolved BOOLEAN DEFAULT 0
);

-- ============================================================================
-- 6. CONFIGURATION AND PARAMETERS
-- ============================================================================

CREATE TABLE IF NOT EXISTS MethodConfiguration (
    ConfigID INTEGER PRIMARY KEY,
    MethodName VARCHAR(100) NOT NULL,
    ParameterName VARCHAR(100) NOT NULL,
    ParameterValue VARCHAR(255),
    DefaultValue VARCHAR(255),
    Description TEXT,
    LastModified DATETIME DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (MethodName, ParameterName)
);

-- ============================================================================
-- 7. INDEXES FOR PERFORMANCE
-- ============================================================================

CREATE INDEX IF NOT EXISTS idx_ClaimsData_CompanyLob ON ClaimsData(CompanyID, LobID);
CREATE INDEX IF NOT EXISTS idx_ClaimsData_AccidentYear ON ClaimsData(AccidentYear, DevelopmentYear);
CREATE INDEX IF NOT EXISTS idx_ReserveCalculation_Date ON ReserveCalculation(CalculationDate);
CREATE INDEX IF NOT EXISTS idx_IBNREstimate_CalcID ON IBNREstimate(CalculationID);
CREATE INDEX IF NOT EXISTS idx_AuditLog_CalcID ON AuditLog(CalculationID);

-- ============================================================================
-- 8. SAMPLE DATA INITIALIZATION
-- ============================================================================

INSERT OR IGNORE INTO Company (CompanyID, CompanyName) VALUES 
(1, 'ReserveEdge Demo Company');

INSERT OR IGNORE INTO LobMaster (LobID, LobName, LobDescription) VALUES 
(1, 'Motor', 'Motor Insurance'),
(2, 'Property', 'Property Insurance'),
(3, 'Liability', 'Liability Insurance'),
(4, 'Workers Comp', 'Workers Compensation');

INSERT OR IGNORE INTO CurrencyMaster (CurrencyID, CurrencyCode, CurrencyName) VALUES 
(1, 'USD', 'US Dollar'),
(2, 'EUR', 'Euro'),
(3, 'GBP', 'British Pound');

INSERT OR IGNORE INTO MethodConfiguration (ConfigID, MethodName, ParameterName, ParameterValue, DefaultValue, Description) VALUES 
(1, 'ChainLadder', 'TailFactor', '1.000', '1.005', 'Tail factor for ultimate projection'),
(2, 'BornhuetterFerguson', 'APEWeighting', '1.0', '1.0', 'All Prior Earned premium weighting'),
(3, 'Mack', 'ConfidenceLevel', '0.75', '0.75', 'Confidence level for reserve estimates'),
(4, 'General', 'MaxOutliersPercent', '5', '5', 'Max percentage of outliers to exclude');


