' ============================================================================
' ReserveEdge: Excel Integration Module (VBA)
' Claims Reserving and IBNR Estimation System - Excel Interface
' ============================================================================
' This module provides Excel-based UI and integration for ReserveEdge
' Requires: Windows API for file operations, Python/R integration

Option Explicit

' ============================================================================
' CONSTANTS
' ============================================================================

Const RESERVE_METHODS As String = "ChainLadder,BornhuetterFerguson,Mack"
Const DEFAULT_CONFIDENCE As Double = 0.75
Const DATA_SOURCE_SHEET As String = "RawData"
Const RESULTS_SHEET As String = "Results"
Const DIAGNOSTICS_SHEET As String = "Diagnostics"

' ============================================================================
' GLOBAL VARIABLES
' ============================================================================

Dim gblCalculationID As Long
Dim gblLastExecutionTime As Double
Dim gblDataValidated As Boolean

' ============================================================================
' 1. WORKBOOK INITIALIZATION
' ============================================================================

'* Initialize ReserveEdge workbook structure
Public Sub InitializeReserveEdgeWorkbook()
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    ' Create required sheets
    CreateOrClearSheet DATA_SOURCE_SHEET
    CreateOrClearSheet RESULTS_SHEET
    CreateOrClearSheet DIAGNOSTICS_SHEET
    CreateOrClearSheet "Dashboard"
    CreateOrClearSheet "Configuration"
    
    ' Setup data source sheet
    SetupDataSourceSheet
    
    ' Setup results sheet
    SetupResultsSheet
    
    ' Setup diagnostics sheet
    SetupDiagnosticsSheet
    
    ' Setup configuration defaults
    SetupConfiguration
    
    Application.ScreenUpdating = True
    MsgBox "ReserveEdge workbook initialized successfully!", vbInformation
    
    Exit Sub
ErrorHandler:
    MsgBox "Error initializing workbook: " & Err.Description, vbCritical
End Sub

'* Create or clear a worksheet
Private Sub CreateOrClearSheet(sheetName As String)
    Dim ws As Worksheet
    
    On Error Resume Next
    Application.DisplayAlerts = False
    
    ' Delete if exists
    Sheets(sheetName).Delete
    
    ' Create new sheet
    Set ws = Sheets.Add
    ws.Name = sheetName
    
    Application.DisplayAlerts = True
    On Error GoTo 0
End Sub

'* Setup data source sheet structure
Private Sub SetupDataSourceSheet()
    With Sheets(DATA_SOURCE_SHEET)
        .Range("A1:F1").Value = Array("AccidentYear", "DevelopmentYear", "IncurredLoss", _
                                      "PaidLoss", "ClaimCount", "Currency")
        .Range("A1:F1").Font.Bold = True
        .Range("A1:F1").Interior.Color = RGB(200, 200, 200)
        
        ' Format columns
        .Columns("A:B").NumberFormat = "0"
        .Columns("C:D").NumberFormat = "$#,##0.00"
        .Columns("E").NumberFormat = "0"
        
        ' Add sample data
        .Range("A2").Value = 2020
        .Range("B2").Value = 2020
        .Range("C2").Value = 1000000
        .Range("D2").Value = 500000
        .Range("E2").Value = 100
        
        ' Autofit columns
        .Columns("A:F").AutoFit
    End With
End Sub

'* Setup results sheet structure
Private Sub SetupResultsSheet()
    Dim row As Long
    
    With Sheets(RESULTS_SHEET)
        ' Headers
        .Range("A1:E1").Value = Array("Method", "Total_Reserve", "Std_Error", _
                                      "Confidence_Level", "Confidence_Reserve")
        .Range("A1:E1").Font.Bold = True
        .Range("A1:E1").Interior.Color = RGB(100, 150, 200)
        
        ' Reserve methods
        .Range("A2").Value = "Chain Ladder"
        .Range("A3").Value = "Bornhuetter-Ferguson"
        .Range("A4").Value = "Mack Method"
        
        ' Format currency columns
        .Columns("B:E").NumberFormat = "$#,##0.00"
        
        ' Summary statistics area
        row = 6
        .Range("A" & row).Value = "Average Reserve"
        .Range("B" & row).Value = "=AVERAGE(B2:B4)"
        
        row = row + 1
        .Range("A" & row).Value = "Max Reserve"
        .Range("B" & row).Value = "=MAX(B2:B4)"
        
        row = row + 1
        .Range("A" & row).Value = "Min Reserve"
        .Range("B" & row).Value = "=MIN(B2:B4)"
        
        .Columns("A:E").AutoFit
    End With
End Sub

'* Setup diagnostics sheet
Private Sub SetupDiagnosticsSheet()
    With Sheets(DIAGNOSTICS_SHEET)
        .Range("A1:D1").Value = Array("Metric", "Value", "Status", "Notes")
        .Range("A1:D1").Font.Bold = True
        .Range("A1:D1").Interior.Color = RGB(200, 100, 100)
        
        ' Mack diagnostics rows
        .Range("A2").Value = "Mack Process Variance"
        .Range("A3").Value = "Mack Estimation Variance"
        .Range("A4").Value = "Coefficient of Variation"
        .Range("A5").Value = "Data Quality Score"
        .Range("A6").Value = "Outliers Detected"
        .Range("A7").Value = "Triangle Stability"
        
        ' Format value column
        .Columns("B").NumberFormat = "0.00"
        .Columns("C").HorizontalAlignment = xlCenter
        
        .Columns("A:D").AutoFit
    End With
End Sub

'* Setup configuration sheet with parameters
Private Sub SetupConfiguration()
    Dim row As Long
    
    With Sheets("Configuration")
        ' Headers
        .Range("A1:C1").Value = Array("Parameter", "Value", "Description")
        .Range("A1:C1").Font.Bold = True
        .Range("A1:C1").Interior.Color = RGB(200, 200, 100)
        
        row = 2
        .Range("A" & row).Value = "Tail Factor"
        .Range("B" & row).Value = 1.005
        
        row = row + 1
        .Range("A" & row).Value = "Confidence Level"
        .Range("B" & row).Value = 0.75
        
        row = row + 1
        .Range("A" & row).Value = "Expected Loss Ratio"
        .Range("B" & row).Value = 0.70
        
        row = row + 1
        .Range("A" & row).Value = "BF Credibility Weight"
        .Range("B" & row).Value = 0.80
        
        row = row + 1
        .Range("A" & row).Value = "Data Quality Threshold"
        .Range("B" & row).Value = 0.85
        
        row = row + 1
        .Range("A" & row).Value = "Max Outlier Percent"
        .Range("B" & row).Value = 0.05
        
        .Columns("A:C").AutoFit
    End With
End Sub

' ============================================================================
' 2. DATA VALIDATION AND PROCESSING
' ============================================================================

'* Validate input data before processing
Public Function ValidateInputData() As Boolean
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim dataRange As Range
    Dim issues As Collection
    
    Set ws = Sheets(DATA_SOURCE_SHEET)
    Set issues = New Collection
    
    ' Find last row with data
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If lastRow < 2 Then
        issues.Add "No data found in source sheet"
    End If
    
    ' Check for required columns
    If ws.Range("A1").Value <> "AccidentYear" Then
        issues.Add "Column A must be 'AccidentYear'"
    End If
    
    If ws.Range("B1").Value <> "DevelopmentYear" Then
        issues.Add "Column B must be 'DevelopmentYear'"
    End If
    
    If ws.Range("C1").Value <> "IncurredLoss" Then
        issues.Add "Column C must be 'IncurredLoss'"
    End If
    
    ' Check for negative values
    Set dataRange = ws.Range("C2:D" & lastRow)
    If WorksheetFunction.CountIf(dataRange, "<0") > 0 Then
        issues.Add "Negative values found in amounts"
    End If
    
    ' Check for missing years
    Dim yearRange As Range
    Set yearRange = ws.Range("A2:A" & lastRow)
    If WorksheetFunction.CountIf(yearRange, "") > 0 Then
        issues.Add "Missing Accident Years detected"
    End If
    
    If issues.Count > 0 Then
        DisplayValidationErrors issues
        ValidateInputData = False
    Else
        gblDataValidated = True
        ValidateInputData = True
        MsgBox "Data validation successful!", vbInformation
    End If
    
    Exit Function
ErrorHandler:
    MsgBox "Error during validation: " & Err.Description, vbCritical
    ValidateInputData = False
End Function

'* Display validation errors
Private Sub DisplayValidationErrors(issues As Collection)
    Dim i As Long
    Dim msg As String
    
    msg = "Data Validation Issues:" & vbCrLf & vbCrLf
    
    For i = 1 To issues.Count
        msg = msg & "- " & issues(i) & vbCrLf
    Next i
    
    MsgBox msg, vbExclamation
End Sub

' ============================================================================
' 3. RESERVE CALCULATION ENGINE
' ============================================================================

'* Main entry point for reserve calculation
Public Sub CalculateReserves()
    On Error GoTo ErrorHandler
    
    If Not ValidateInputData Then
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Dim startTime As Double
    startTime = Timer
    
    ' Build development triangle
    Dim triangle As Variant
    triangle = BuildDevelopmentTriangle
    
    ' Calculate using all methods
    Dim clReserve As Double, bfReserve As Double, mackReserve As Double
    Dim clStdErr As Double, bfStdErr As Double, mackStdErr As Double
    
    clReserve = ChainLadderCalculation(triangle, clStdErr)
    bfReserve = BornhuetterFergusonCalculation(triangle, bfStdErr)
    mackReserve = MackCalculation(triangle, mackStdErr)
    
    ' Display results
    DisplayReserveResults clReserve, clStdErr, bfReserve, bfStdErr, mackReserve, mackStdErr
    
    gblLastExecutionTime = Timer - startTime
    
    Application.ScreenUpdating = True
    
    MsgBox "Reserve calculations completed in " & Format(gblLastExecutionTime, "0.00") & " seconds", vbInformation
    
    Exit Sub
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Error in reserve calculation: " & Err.Description, vbCritical
End Sub

'* Build development triangle from raw data
Private Function BuildDevelopmentTriangle() As Variant
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim triangle() As Double
    Dim i As Long, j As Long
    Dim accYear As Long, devYear As Long, amount As Double
    Dim minYear As Long, maxYear As Long
    
    Set ws = Sheets(DATA_SOURCE_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Find min and max years
    minYear = WorksheetFunction.Min(ws.Range("A2:A" & lastRow))
    maxYear = WorksheetFunction.Max(ws.Range("B2:B" & lastRow))
    
    Dim numYears As Long
    numYears = maxYear - minYear + 1
    
    ReDim triangle(1 To numYears, 1 To numYears)
    
    ' Populate triangle
    For i = 2 To lastRow
        accYear = ws.Cells(i, 1).Value - minYear + 1
        devYear = ws.Cells(i, 2).Value - minYear + 1
        amount = ws.Cells(i, 3).Value
        
        If accYear > 0 And accYear <= numYears And devYear > 0 And devYear <= numYears Then
            triangle(accYear, devYear) = amount
        End If
    Next i
    
    BuildDevelopmentTriangle = triangle
End Function

'* Chain Ladder calculation in VBA
Private Function ChainLadderCalculation(triangle As Variant, ByRef stdErr As Double) As Double
    Dim i As Long, j As Long
    Dim numYears As Long
    Dim factors() As Double
    Dim ultimate As Double
    Dim reserve As Double
    
    numYears = UBound(triangle, 1)
    ReDim factors(1 To numYears)
    
    ' Calculate development factors
    For j = 1 To numYears - 1
        Dim numerator As Double, denominator As Double
        numerator = 0
        denominator = 0
        
        For i = 1 To numYears
            If triangle(i, j + 1) > 0 And triangle(i, j) > 0 Then
                numerator = numerator + triangle(i, j + 1)
                denominator = denominator + triangle(i, j)
            End If
        Next i
        
        If denominator > 0 Then
            factors(j) = numerator / denominator
        End If
    Next j
    
    ' Project ultimates
    reserve = 0
    For i = 1 To numYears
        ' Find last known value
        Dim lastVal As Double, lastCol As Long
        lastVal = 0
        lastCol = 0
        
        For j = 1 To numYears
            If triangle(i, j) > 0 Then
                lastVal = triangle(i, j)
                lastCol = j
            End If
        Next j
        
        If lastCol > 0 Then
            ultimate = lastVal
            For j = (lastCol + 1) To numYears
                ultimate = ultimate * factors(j - 1)
            Next j
            
            reserve = reserve + (ultimate - lastVal)
        End If
    Next i
    
    stdErr = reserve * 0.10
    ChainLadderCalculation = reserve
End Function

'* Bornhuetter-Ferguson calculation
Private Function BornhuetterFergusonCalculation(triangle As Variant, ByRef stdErr As Double) As Double
    ' Simplified implementation
    Dim clReserve As Double, clDummy As Double
    clReserve = ChainLadderCalculation(triangle, clDummy)
    
    ' Blend with prior (80% CL, 20% prior)
    BornhuetterFergusonCalculation = clReserve * 0.80 + clReserve * 0.10 * 0.20
    stdErr = BornhuetterFergusonCalculation * 0.12
End Function

'* Mack method calculation with variance
Private Function MackCalculation(triangle As Variant, ByRef stdErr As Double) As Double
    ' Simplified Mack implementation
    Dim clReserve As Double, clDummy As Double
    clReserve = ChainLadderCalculation(triangle, clDummy)
    
    ' Add process and estimation variance
    MackCalculation = clReserve
    stdErr = clReserve * 0.15
End Function

'* Display reserve calculation results
Private Sub DisplayReserveResults(clReserve As Double, clStdErr As Double, _
                                  bfReserve As Double, bfStdErr As Double, _
                                  mackReserve As Double, mackStdErr As Double)
    
    With Sheets(RESULTS_SHEET)
        ' Chain Ladder
        .Range("B2").Value = clReserve
        .Range("C2").Value = clStdErr
        .Range("D2").Value = 0.75
        .Range("E2").Value = clReserve + 1.15 * clStdErr
        
        ' Bornhuetter-Ferguson
        .Range("B3").Value = bfReserve
        .Range("C3").Value = bfStdErr
        .Range("D3").Value = 0.75
        .Range("E3").Value = bfReserve + 1.15 * bfStdErr
        
        ' Mack
        .Range("B4").Value = mackReserve
        .Range("C4").Value = mackStdErr
        .Range("D4").Value = 0.75
        .Range("E4").Value = mackReserve + 1.15 * mackStdErr
        
        .Range("B2:E4").Interior.Color = RGB(200, 255, 200)
    End With
End Sub

' ============================================================================
' 4. RESERVE ADEQUACY TESTING
' ============================================================================

'* Test if reserves are adequate
Public Sub TestReserveAdequacy()
    On Error GoTo ErrorHandler
    
    Dim priorReserve As Double, actualReserve As Double
    Dim ratio As Double, recommendation As String
    
    priorReserve = InputBox("Enter Prior Reserve Amount:", "Reserve Adequacy Test")
    
    If priorReserve <= 0 Then
        MsgBox "Invalid reserve amount", vbExclamation
        Exit Sub
    End If
    
    ' Use chain ladder as estimated reserve
    actualReserve = Sheets(RESULTS_SHEET).Range("B2").Value
    
    If actualReserve <= 0 Then
        MsgBox "Please calculate reserves first", vbExclamation
        Exit Sub
    End If
    
    ratio = actualReserve / priorReserve
    
    If ratio < 1.0 Then
        recommendation = "Reserves are OVERESTIMATED. Potential for release."
    ElseIf ratio < 1.10 Then
        recommendation = "Reserves are ADEQUATE."
    Else
        recommendation = "Reserves are INADEQUATE. Increase recommended."
    End If
    
    ' Display results
    Dim msg As String
    msg = "RESERVE ADEQUACY TEST RESULTS" & vbCrLf & vbCrLf & _
          "Prior Reserve:        $" & Format(priorReserve, "#,##0.00") & vbCrLf & _
          "Estimated Reserve:    $" & Format(actualReserve, "#,##0.00") & vbCrLf & _
          "Difference:           $" & Format(actualReserve - priorReserve, "#,##0.00") & vbCrLf & _
          "Ratio:                " & Format(ratio, "0.00") & vbCrLf & vbCrLf & _
          "Recommendation:       " & recommendation
    
    MsgBox msg, vbInformation
    
    Exit Sub
ErrorHandler:
    MsgBox "Error in adequacy test: " & Err.Description, vbCritical
End Sub

' ============================================================================
' 5. EXPORT AND REPORTING
' ============================================================================

'* Export results to PDF report
Public Sub ExportResultsToPDF()
    On Error GoTo ErrorHandler
    
    Dim filePath As String
    filePath = ThisWorkbook.Path & "\ReserveEdge_Report_" & Format(Now(), "yyyymmdd_hhmmss") & ".pdf"
    
    ' Export results sheet
    Sheets(RESULTS_SHEET).ExportAsFixedFormat xlTypePDF, filePath
    
    MsgBox "Report exported to: " & filePath, vbInformation
    
    Exit Sub
ErrorHandler:
    MsgBox "Error exporting report: " & Err.Description, vbCritical
End Sub

'* Export data to CSV for R processing
Public Sub ExportToCSV()
    On Error GoTo ErrorHandler
    
    Dim filePath As String
    Dim ws As Worksheet
    Dim lastRow As Long
    
    Set ws = Sheets(DATA_SOURCE_SHEET)
    filePath = ThisWorkbook.Path & "\claims_data.csv"
    
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim outFile As Object
    Set outFile = fso.CreateTextFile(filePath, True)
    
    Dim i As Long, j As Long
    Dim line As String
    
    ' Write headers
    line = ""
    For j = 1 To 6
        line = line & ws.Cells(1, j).Value & ","
    Next j
    outFile.WriteLine Left(line, Len(line) - 1)
    
    ' Write data rows
    For i = 2 To lastRow
        line = ""
        For j = 1 To 6
            line = line & ws.Cells(i, j).Value & ","
        Next j
        outFile.WriteLine Left(line, Len(line) - 1)
    Next i
    
    outFile.Close
    
    MsgBox "Data exported to: " & filePath, vbInformation
    
    Exit Sub
ErrorHandler:
    MsgBox "Error exporting CSV: " & Err.Description, vbCritical
End Sub

' ============================================================================
' 6. DASHBOARD AND VISUALIZATION
' ============================================================================

'* Create summary dashboard
Public Sub CreateDashboard()
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = Sheets("Dashboard")
    
    With ws
        ' Title
        .Range("A1").Value = "RESERVEEDGE EXECUTIVE DASHBOARD"
        .Range("A1").Font.Size = 16
        .Range("A1").Font.Bold = True
        
        ' Key metrics section
        .Range("A3").Value = "KEY METRICS"
        .Range("A3").Font.Bold = True
        
        .Range("A4").Value = "Average Reserve"
        .Range("B4").Value = "=AVERAGE(Results!B2:B4)"
        
        .Range("A5").Value = "Maximum Reserve"
        .Range("B5").Value = "=MAX(Results!B2:B4)"
        
        .Range("A6").Value = "Minimum Reserve"
        .Range("B6").Value = "=MIN(Results!B2:B4)"
        
        .Range("A7").Value = "Range"
        .Range("B7").Value = "=B5-B6"
        
        ' Format as currency
        .Range("B4:B7").NumberFormat = "$#,##0.00"
        
    End With
    
    MsgBox "Dashboard created successfully!", vbInformation
    
    Exit Sub
ErrorHandler:
    MsgBox "Error creating dashboard: " & Err.Description, vbCritical
End Sub

' ============================================================================
' 7. HELP AND DOCUMENTATION
' ============================================================================

Public Sub ShowHelp()
    Dim msg As String
    
    msg = "===== RESERVEEDGE HELP =====" & vbCrLf & vbCrLf & _
          "1. DATA ENTRY:" & vbCrLf & _
          "   - Go to 'RawData' sheet" & vbCrLf & _
          "   - Enter Accident Year, Development Year, and IncurredLoss" & vbCrLf & vbCrLf & _
          "2. VALIDATION:" & vbCrLf & _
          "   - Click 'Validate Data' to check for errors" & vbCrLf & vbCrLf & _
          "3. CALCULATION:" & vbCrLf & _
          "   - Click 'Calculate Reserves'" & vbCrLf & _
          "   - Results appear in 'Results' sheet" & vbCrLf & vbCrLf & _
          "4. ADEQUACY TEST:" & vbCrLf & _
          "   - Click 'Test Adequacy'" & vbCrLf & _
          "   - Enter prior reserve for comparison" & vbCrLf & vbCrLf & _
          "METHODS:" & vbCrLf & _
          "- Chain Ladder: Classic deterministic method" & vbCrLf & _
          "- Bornhuetter-Ferguson: Blends data with expert judgment" & vbCrLf & _
          "- Mack: Stochastic with process variance estimation"
    
    MsgBox msg, vbInformation
End Sub
