Option Explicit

'==================================================================
' SOLAR KPI REPORT MACRO
' Input : fact_inverter_daily_excel.csv  (1 row per inverter per day)
' Run   : RunAll   (or run the steps one by one)
' Steps : ImportKPIs -> BuildSummary -> HighlightOutages
'         -> BuildReport -> ExportReportPDF
' Sheets created: Data, Summary, Report
'==================================================================

Private Const DATA_SHEET As String = "Data"
Private Const SUMMARY_SHEET As String = "Summary"
Private Const REPORT_SHEET As String = "Report"

' A day below this availability counts as an outage day
Private Const OUTAGE_LIMIT As Double = 0.9

' Data sheet columns (same order as the CSV):
' A Plant | B date | C SOURCE_KEY | D energy_kwh | E reference_yield_h
' F availability | G loss_kwh | H avg_module_temp_c | I final_yield_h
' J performance_ratio | K inverter_efficiency | L revenue_loss_inr
' M missing_share | N zero_share | O Inverter | P InvKey
' Q Status | R likely_cause


'------------------------------------------------------------------
' RUN EVERYTHING
'------------------------------------------------------------------
Public Sub RunAll()
    If Not ImportKPIs() Then Exit Sub
    BuildSummary
    HighlightOutages
    BuildReport
    ExportReportPDF
End Sub


'------------------------------------------------------------------
' 1. LOAD THE DAILY KPIs FROM THE CSV INTO THE "Data" SHEET
'------------------------------------------------------------------
Public Function ImportKPIs() As Boolean
    Dim f As Variant
    Dim wbSrc As Workbook
    Dim wsData As Worksheet

    f = Application.GetOpenFilename("CSV files (*.csv),*.csv", , _
            "Select fact_inverter_daily_excel.csv")
    If VarType(f) = vbBoolean Then Exit Function      ' user pressed Cancel

    Application.ScreenUpdating = False
    Set wbSrc = Workbooks.Open(Filename:=CStr(f), ReadOnly:=True)

    ' Make sure it is the right file
    If CStr(wbSrc.Worksheets(1).Range("Q1").Value) <> "Status" Then
        wbSrc.Close SaveChanges:=False
        Application.ScreenUpdating = True
        MsgBox "This does not look like fact_inverter_daily_excel.csv" & vbCrLf & _
               "(cell Q1 should say Status).", vbExclamation
        Exit Function
    End If

    Set wsData = GetOrCreateSheet(DATA_SHEET)
    wsData.Cells.Clear
    wbSrc.Worksheets(1).UsedRange.Copy Destination:=wsData.Range("A1")
    Application.CutCopyMode = False
    wbSrc.Close SaveChanges:=False

    With wsData
        .Rows(1).Font.Bold = True
        .Columns("B").NumberFormat = "dd-mmm-yyyy"
        .Columns("F").NumberFormat = "0.0%"
        .Columns("J:K").NumberFormat = "0.0%"
        .Columns("A:R").AutoFit
    End With

    Application.ScreenUpdating = True
    ImportKPIs = True
End Function


'------------------------------------------------------------------
' 2. ONE ROW PER INVERTER: ENERGY, LOSS, AVAILABILITY, PR INDEX, STATUS
'------------------------------------------------------------------
Public Sub BuildSummary()
    Dim wsD As Worksheet, wsS As Worksheet
    Dim n As Long, r As Long, outRow As Long, lastS As Long
    Dim seen As Object
    Dim k As String
    Dim plantRng As String, invRng As String
    Dim curPlant As String, startRow As Long, pCount As Long

    If Not SheetExists(DATA_SHEET) Then
        MsgBox "Run ImportKPIs first (there is no Data sheet yet).", vbExclamation
        Exit Sub
    End If
    Set wsD = ThisWorkbook.Worksheets(DATA_SHEET)
    n = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    If n < 2 Then
        MsgBox "The Data sheet is empty.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Set wsS = GetOrCreateSheet(SUMMARY_SHEET)
    wsS.Cells.Clear

    wsS.Range("A1:J1").Value = Array("Plant", "Inverter", "Energy (MWh)", _
        "Energy lost (MWh)", "Revenue loss (INR lakh)", "Avg availability", _
        "Avg PR (est.)", "PR index", "Status", "Likely cause")

    ' --- list each Plant + Inverter once, with its status from the Python analysis
    Set seen = CreateObject("Scripting.Dictionary")
    outRow = 1
    For r = 2 To n
        k = CStr(wsD.Cells(r, "A").Value) & "|" & CStr(wsD.Cells(r, "O").Value)
        If Not seen.Exists(k) Then
            seen.Add k, True
            outRow = outRow + 1
            wsS.Cells(outRow, "A").Value = wsD.Cells(r, "A").Value
            wsS.Cells(outRow, "B").Value = wsD.Cells(r, "O").Value
            wsS.Cells(outRow, "I").Value = wsD.Cells(r, "Q").Value
            wsS.Cells(outRow, "J").Value = wsD.Cells(r, "R").Value
        End If
    Next r
    lastS = outRow

    ' --- KPI formulas (live: they read the Data sheet)
    plantRng = "Data!$A$2:$A$" & n
    invRng = "Data!$O$2:$O$" & n
    wsS.Range("C2:C" & lastS).Formula = "=SUMIFS(Data!$D$2:$D$" & n & "," & _
        plantRng & ",$A2," & invRng & ",$B2)/1000"
    wsS.Range("D2:D" & lastS).Formula = "=SUMIFS(Data!$G$2:$G$" & n & "," & _
        plantRng & ",$A2," & invRng & ",$B2)/1000"
    wsS.Range("E2:E" & lastS).Formula = "=SUMIFS(Data!$L$2:$L$" & n & "," & _
        plantRng & ",$A2," & invRng & ",$B2)/100000"
    wsS.Range("F2:F" & lastS).Formula = "=AVERAGEIFS(Data!$F$2:$F$" & n & "," & _
        plantRng & ",$A2," & invRng & ",$B2)"
    wsS.Range("G2:G" & lastS).Formula = "=AVERAGEIFS(Data!$J$2:$J$" & n & "," & _
        plantRng & ",$A2," & invRng & ",$B2)"

    Application.Calculate

    ' --- sort: by plant, then biggest energy loss first
    With wsS.Sort
        .SortFields.Clear
        .SortFields.Add Key:=wsS.Range("A2:A" & lastS), SortOn:=xlSortOnValues, Order:=xlAscending
        .SortFields.Add Key:=wsS.Range("D2:D" & lastS), SortOn:=xlSortOnValues, Order:=xlDescending
        .SetRange wsS.Range("A1:J" & lastS)
        .Header = xlYes
        .Apply
    End With

    ' --- benchmark table: median PR of each plant (rows are grouped by plant now)
    wsS.Range("L1:M1").Value = Array("Plant", "Median avg PR (benchmark)")
    pCount = 0
    r = 2
    Do While r <= lastS
        curPlant = CStr(wsS.Cells(r, "A").Value)
        startRow = r
        Do While r <= lastS
            If CStr(wsS.Cells(r, "A").Value) <> curPlant Then Exit Do
            r = r + 1
        Loop
        pCount = pCount + 1
        wsS.Cells(pCount + 1, "L").Value = curPlant
        wsS.Cells(pCount + 1, "M").Value = Application.WorksheetFunction.Median( _
            wsS.Range("G" & startRow & ":G" & (r - 1)))
    Loop

    ' --- PR index: 1.00 = the median inverter of that plant
    wsS.Range("H2:H" & lastS).Formula = "=G2/VLOOKUP($A2,$L$2:$M$" & (pCount + 1) & ",2,FALSE)"

    ' --- number formats and look
    wsS.Range("C2:D" & lastS).NumberFormat = "#,##0.0"
    wsS.Range("E2:E" & lastS).NumberFormat = "0.00"
    wsS.Range("F2:G" & lastS).NumberFormat = "0.0%"
    wsS.Range("H2:H" & lastS).NumberFormat = "0.000"
    wsS.Range("M2:M" & (pCount + 1)).NumberFormat = "0.0%"
    StyleHeader wsS.Range("A1:J1")
    StyleHeader wsS.Range("L1:M1")

    ' --- highlight inverters that need attention (conditional formatting)
    wsS.Activate
    wsS.Range("A2").Select          ' relative references in the rule start from the active cell
    With wsS.Range("A2:J" & lastS).FormatConditions
        .Delete
        With .Add(Type:=xlExpression, Formula1:="=$I2=""Needs attention""")
            .Interior.Color = RGB(251, 224, 224)
            .Font.Color = RGB(160, 30, 30)
        End With
    End With

    wsS.Columns("A:M").AutoFit
    wsS.Columns("J").ColumnWidth = 60
    ActiveWindow.FreezePanes = False
    wsS.Range("A2").Select
    ActiveWindow.FreezePanes = True

    Application.ScreenUpdating = True
End Sub


'------------------------------------------------------------------
' 3. MARK OUTAGE DAYS (availability below 90%) ON THE Data SHEET
'------------------------------------------------------------------
Public Sub HighlightOutages()
    Dim wsD As Worksheet
    Dim n As Long

    If Not SheetExists(DATA_SHEET) Then
        MsgBox "Run ImportKPIs first (there is no Data sheet yet).", vbExclamation
        Exit Sub
    End If
    Set wsD = ThisWorkbook.Worksheets(DATA_SHEET)
    n = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row

    With wsD.Range("F2:F" & n).FormatConditions
        .Delete
        With .Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="=" & Trim(Str(OUTAGE_LIMIT)))
            .Interior.Color = RGB(251, 224, 224)
            .Font.Color = RGB(160, 30, 30)
        End With
    End With
End Sub


'------------------------------------------------------------------
' 4. ONE-PAGE REPORT: PLANT KPIs + TOP 5 LOSS INVERTERS PER PLANT
'------------------------------------------------------------------
Public Sub BuildReport()
    Dim wsD As Worksheet, wsS As Worksheet, wsR As Worksheet
    Dim n As Long, lastS As Long, r As Long, outRow As Long, i As Long, src As Long
    Dim plants As Object
    Dim p As Variant
    Dim firstRow As Long
    Dim notes As Variant

    If Not SheetExists(DATA_SHEET) Or Not SheetExists(SUMMARY_SHEET) Then
        MsgBox "Run ImportKPIs and BuildSummary first.", vbExclamation
        Exit Sub
    End If
    Set wsD = ThisWorkbook.Worksheets(DATA_SHEET)
    Set wsS = ThisWorkbook.Worksheets(SUMMARY_SHEET)
    n = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    lastS = wsS.Cells(wsS.Rows.Count, "A").End(xlUp).Row

    Application.ScreenUpdating = False
    Set wsR = GetOrCreateSheet(REPORT_SHEET)
    wsR.Cells.Clear

    wsR.Range("A1").Value = "Solar Plant Performance Report"
    wsR.Range("A1").Font.Size = 16
    wsR.Range("A1").Font.Bold = True
    wsR.Range("A2").Formula = "=""Period: ""&TEXT(MIN(Data!$B$2:$B$" & n & "),""dd mmm yyyy"")&"" to ""&TEXT(MAX(Data!$B$2:$B$" & n & "),""dd mmm yyyy"")"

    ' --- list the plants (first row of each plant in Summary = its biggest loss)
    Set plants = CreateObject("Scripting.Dictionary")
    For r = 2 To lastS
        If Not plants.Exists(CStr(wsS.Cells(r, "A").Value)) Then
            plants.Add CStr(wsS.Cells(r, "A").Value), r
        End If
    Next r

    ' --- table 1: plant KPIs
    wsR.Range("A4:F4").Value = Array("Plant", "Energy (MWh)", "Availability", _
        "Energy lost (MWh)", "Revenue loss (INR lakh)", "Inverters flagged")
    StyleHeader wsR.Range("A4:F4")
    outRow = 4
    For Each p In plants.Keys
        outRow = outRow + 1
        wsR.Cells(outRow, "A").Value = CStr(p)
        wsR.Cells(outRow, "B").Formula = "=SUMIFS(Data!$D$2:$D$" & n & ",Data!$A$2:$A$" & n & ",$A" & outRow & ")/1000"
        wsR.Cells(outRow, "C").Formula = "=AVERAGEIFS(Data!$F$2:$F$" & n & ",Data!$A$2:$A$" & n & ",$A" & outRow & ")"
        wsR.Cells(outRow, "D").Formula = "=SUMIFS(Data!$G$2:$G$" & n & ",Data!$A$2:$A$" & n & ",$A" & outRow & ")/1000"
        wsR.Cells(outRow, "E").Formula = "=SUMIFS(Data!$L$2:$L$" & n & ",Data!$A$2:$A$" & n & ",$A" & outRow & ")/100000"
        wsR.Cells(outRow, "F").Formula = "=COUNTIFS(Summary!$A$2:$A$" & lastS & ",$A" & outRow & _
            ",Summary!$I$2:$I$" & lastS & ",""Needs attention"")"
        wsR.Cells(outRow, "B").NumberFormat = "#,##0.0"
        wsR.Cells(outRow, "C").NumberFormat = "0.0%"
        wsR.Cells(outRow, "D").NumberFormat = "#,##0.0"
        wsR.Cells(outRow, "E").NumberFormat = "0.00"
    Next p

    ' --- table 2: top 5 inverters by energy lost, per plant
    outRow = outRow + 2
    wsR.Cells(outRow, "A").Value = "Top 5 inverters by energy lost"
    wsR.Cells(outRow, "A").Font.Bold = True
    outRow = outRow + 1
    wsR.Range("A" & outRow & ":F" & outRow).Value = Array("Plant", "Inverter", _
        "Energy lost (MWh)", "Avg availability", "PR index", "Status")
    StyleHeader wsR.Range("A" & outRow & ":F" & outRow)
    Dim t2First As Long
    t2First = outRow + 1

    For Each p In plants.Keys
        firstRow = plants(p)
        For i = 0 To 4
            src = firstRow + i
            If src <= lastS Then
                If CStr(wsS.Cells(src, "A").Value) = CStr(p) Then
                    outRow = outRow + 1
                    wsR.Cells(outRow, "A").Formula = "=Summary!A" & src
                    wsR.Cells(outRow, "B").Formula = "=Summary!B" & src
                    wsR.Cells(outRow, "C").Formula = "=Summary!D" & src
                    wsR.Cells(outRow, "D").Formula = "=Summary!F" & src
                    wsR.Cells(outRow, "E").Formula = "=Summary!H" & src
                    wsR.Cells(outRow, "F").Formula = "=Summary!I" & src
                    wsR.Cells(outRow, "C").NumberFormat = "#,##0.0"
                    wsR.Cells(outRow, "D").NumberFormat = "0.0%"
                    wsR.Cells(outRow, "E").NumberFormat = "0.000"
                End If
            End If
        Next i
    Next p

    ' red text where the status says "Needs attention"
    With wsR.Range("F" & t2First & ":F" & outRow).FormatConditions
        .Delete
        With .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Needs attention""")
            .Interior.Color = RGB(251, 224, 224)
            .Font.Color = RGB(160, 30, 30)
        End With
    End With

    ' --- assumptions (a reader must know what the numbers rest on)
    outRow = outRow + 2
    wsR.Cells(outRow, "A").Value = "Assumptions"
    wsR.Cells(outRow, "A").Font.Bold = True
    notes = Array( _
        "1) Energy lost = shortfall against the median inverter at the same time (peer benchmark).", _
        "2) Revenue loss uses an assumed tariff of INR 4 per kWh.", _
        "3) Plant capacity is estimated from peak DC power, so absolute PR is indicative; PR index (1.00 = plant median) is used to rank inverters.", _
        "4) Availability = share of daylight intervals an inverter was producing. It is not contractual availability.", _
        "5) Status and likely cause come from the rule-based Python analysis.")
    For i = 0 To UBound(notes)
        outRow = outRow + 1
        wsR.Cells(outRow, "A").Value = notes(i)
    Next i

    wsR.Columns("A:F").ColumnWidth = 22
    Application.ScreenUpdating = True
End Sub


'------------------------------------------------------------------
' 5. EXPORT THE REPORT SHEET AS A PDF
'------------------------------------------------------------------
Public Sub ExportReportPDF()
    Dim ws As Worksheet
    Dim folder As String, fileName As String

    If Not SheetExists(REPORT_SHEET) Then
        MsgBox "Run BuildReport first.", vbExclamation
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets(REPORT_SHEET)

    folder = ThisWorkbook.Path
    If Len(folder) = 0 Then folder = Environ("USERPROFILE") & "\Documents"   ' workbook not saved yet
    fileName = folder & "\Solar_Performance_Report_" & Format(Date, "yyyymmdd") & ".pdf"

    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With

    ws.ExportAsFixedFormat Type:=xlTypePDF, fileName:=fileName, _
        Quality:=xlQualityStandard, IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, OpenAfterPublish:=True

    MsgBox "Report saved:" & vbCrLf & fileName, vbInformation
End Sub


'==================================================================
' SMALL HELPERS
'==================================================================
Private Sub StyleHeader(rng As Range)
    rng.Font.Bold = True
    rng.Font.Color = RGB(255, 255, 255)
    rng.Interior.Color = RGB(27, 42, 65)
End Sub

Private Function SheetExists(nm As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nm Then
            SheetExists = True
            Exit Function
        End If
    Next ws
End Function

Private Function GetOrCreateSheet(nm As String) As Worksheet
    If Not SheetExists(nm) Then
        ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)).Name = nm
    End If
    Set GetOrCreateSheet = ThisWorkbook.Worksheets(nm)
End Function
