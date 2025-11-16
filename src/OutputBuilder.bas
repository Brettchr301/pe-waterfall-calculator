Attribute VB_Name = "OutputBuilder"
Option Explicit

' ============================================================================
' OutputBuilder.bas - Output formatting and report generation
' v2 - Extracted from WaterfallEngine. All presentation logic lives here now.
'
' Creates the distribution schedule, cashflow summary, and waterfall
' visualization on output sheets.
' ============================================================================

Private Const OUTPUT_SHEET_DIST As String = "DistributionSchedule"
Private Const OUTPUT_SHEET_CF As String = "CashflowSummary"
Private Const OUTPUT_SHEET_DIAGRAM As String = "WaterfallDiagram"

'
' BuildDistributionSchedule
' Main output: shows the waterfall tiers with LP/GP split at each level
'
Public Sub BuildDistributionSchedule(ByRef result As TWaterfallResult, _
                                      ByRef terms As TFundTerms)
    Dim ws As Worksheet
    Dim r As Long

    Set ws = GetOrCreateSheet(OUTPUT_SHEET_DIST)
    ws.Cells.Clear

    r = 1

    ' Header
    ws.Cells(r, 1).Value = terms.FundName & " - Distribution Waterfall"
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 14
    r = r + 1

    ws.Cells(r, 1).Value = "Waterfall Type: " & terms.WaterfallType
    r = r + 1
    ws.Cells(r, 1).Value = "Run Date: " & Format$(Now, "mm/dd/yyyy hh:mm")
    r = r + 2

    ' Column headers
    ws.Cells(r, 1).Value = "Tier"
    ws.Cells(r, 2).Value = "Description"
    ws.Cells(r, 3).Value = "Amount"
    ws.Cells(r, 4).Value = "LP Share"
    ws.Cells(r, 5).Value = "GP Share"
    ws.Cells(r, 6).Value = "Cumulative"

    Dim headerRow As Long
    headerRow = r
    FormatHeaderRow ws, r

    r = r + 1

    ' Waterfall tiers
    Dim lpPct As Double
    Dim gpPct As Double
    Dim cumulative As Double
    gpPct = terms.GPCommitPct
    lpPct = 1 - gpPct

    ' Tier 1: Return of Capital
    ws.Cells(r, 1).Value = 1
    ws.Cells(r, 2).Value = "Return of Contributed Capital"
    ws.Cells(r, 3).Value = result.ReturnOfCapital
    ws.Cells(r, 4).Value = result.ReturnOfCapital * lpPct
    ws.Cells(r, 5).Value = result.ReturnOfCapital * gpPct
    cumulative = result.ReturnOfCapital
    ws.Cells(r, 6).Value = cumulative
    r = r + 1

    ' Tier 2: Preferred Return
    ws.Cells(r, 1).Value = 2
    ws.Cells(r, 2).Value = "Preferred Return (" & Format$(terms.HurdleRate, "0.0%") & " " & terms.CompoundingMethod & ")"
    ws.Cells(r, 3).Value = result.PreferredReturn
    ws.Cells(r, 4).Value = result.PreferredReturn * lpPct
    ws.Cells(r, 5).Value = result.PreferredReturn * gpPct
    cumulative = cumulative + result.PreferredReturn
    ws.Cells(r, 6).Value = cumulative
    r = r + 1

    ' Tier 3: Catch-Up
    ws.Cells(r, 1).Value = 3
    ws.Cells(r, 2).Value = "GP Catch-Up (" & Format$(terms.CatchUpPct, "0%") & ")"
    ws.Cells(r, 3).Value = result.CatchUp
    ws.Cells(r, 4).Value = result.CatchUp * (1 - terms.CatchUpPct)
    ws.Cells(r, 5).Value = result.CatchUp * terms.CatchUpPct
    cumulative = cumulative + result.CatchUp
    ws.Cells(r, 6).Value = cumulative
    r = r + 1

    ' Tier 4+: Carried Interest
    Dim t As Integer
    For t = 1 To terms.NumCarryTiers
        ws.Cells(r, 1).Value = 3 + t
        If terms.CarryTiers(t).CeilingMultiple > 0 Then
            ws.Cells(r, 2).Value = "Carried Interest - " & Format$(terms.CarryTiers(t).Rate, "0%") & _
                                    " (up to " & Format$(terms.CarryTiers(t).CeilingMultiple, "0.0") & "x)"
        Else
            ws.Cells(r, 2).Value = "Carried Interest - " & Format$(terms.CarryTiers(t).Rate, "0%") & " (uncapped)"
        End If

        Dim tierAmt As Double
        tierAmt = result.GPCarryByTier(t)
        ws.Cells(r, 3).Value = tierAmt
        ws.Cells(r, 4).Value = 0   ' carry goes to GP
        ws.Cells(r, 5).Value = tierAmt
        cumulative = cumulative + tierAmt
        ws.Cells(r, 6).Value = cumulative
        r = r + 1
    Next t

    ' Residual split (what's left after carry at each tier)
    Dim residual As Double
    residual = result.TotalDistributable - cumulative
    If residual > 0.01 Then
        ws.Cells(r, 1).Value = ""
        ws.Cells(r, 2).Value = "Residual LP Distribution"
        ws.Cells(r, 3).Value = residual
        ws.Cells(r, 4).Value = residual
        ws.Cells(r, 5).Value = 0
        cumulative = cumulative + residual
        ws.Cells(r, 6).Value = cumulative
        r = r + 1
    End If

    ' Clawback
    If result.ClawbackAmount > 0 Then
        ws.Cells(r, 1).Value = ""
        ws.Cells(r, 2).Value = "GP Clawback"
        ws.Cells(r, 3).Value = -result.ClawbackAmount
        ws.Cells(r, 4).Value = result.ClawbackAmount
        ws.Cells(r, 5).Value = -result.ClawbackAmount
        ws.Cells(r, 6).Value = cumulative  ' net doesn't change
        ws.Cells(r, 2).Font.Color = RGB(192, 0, 0)
        r = r + 1
    End If

    r = r + 1

    ' Totals
    ws.Cells(r, 2).Value = "Total"
    ws.Cells(r, 2).Font.Bold = True
    ws.Cells(r, 3).Value = result.TotalDistributable
    ws.Cells(r, 4).Value = result.LPShare
    ws.Cells(r, 5).Value = result.GPShare
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 6)).Font.Bold = True
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 6)).Borders(xlEdgeTop).LineStyle = xlDouble
    r = r + 2

    ' Fund metrics
    ws.Cells(r, 1).Value = "Fund Metrics"
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 12
    r = r + 1

    ws.Cells(r, 1).Value = "Net IRR"
    ws.Cells(r, 2).Value = result.FundIRR
    ws.Cells(r, 2).NumberFormat = "0.00%"
    r = r + 1

    ws.Cells(r, 1).Value = "TVPI"
    ws.Cells(r, 2).Value = result.FundTVPI
    ws.Cells(r, 2).NumberFormat = "0.00x"
    r = r + 1

    ws.Cells(r, 1).Value = "DPI"
    ws.Cells(r, 2).Value = result.FundDPI
    ws.Cells(r, 2).NumberFormat = "0.00x"
    r = r + 1

    ws.Cells(r, 1).Value = "RVPI"
    ws.Cells(r, 2).Value = result.FundRVPI
    ws.Cells(r, 2).NumberFormat = "0.00x"
    r = r + 1

    ws.Cells(r, 1).Value = "GP Share %"
    If result.TotalDistributable > 0 Then
        ws.Cells(r, 2).Value = result.GPShare / result.TotalDistributable
    End If
    ws.Cells(r, 2).NumberFormat = "0.00%"
    r = r + 1

    ws.Cells(r, 1).Value = "LP Share %"
    If result.TotalDistributable > 0 Then
        ws.Cells(r, 2).Value = result.LPShare / result.TotalDistributable
    End If
    ws.Cells(r, 2).NumberFormat = "0.00%"

    ' Format
    Call FormatOutput(ws, headerRow)
End Sub

'
' BuildCashflowSummary
' Period-by-period cashflow summary across all deals
'
Public Sub BuildCashflowSummary()
    Dim ws As Worksheet
    Dim r As Long
    Dim i As Long, j As Long

    Set ws = GetOrCreateSheet(OUTPUT_SHEET_CF)
    ws.Cells.Clear

    r = 1
    ws.Cells(r, 1).Value = "Fund Cashflow Summary"
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 14
    r = r + 2

    ' Build a consolidated timeline
    ' Collect all unique dates across all deals
    Dim allDates As Collection
    Set allDates = New Collection

    Dim dtKey As String

    For i = 1 To gNumDeals
        For j = 1 To gDeals(i).NumCashflows
            dtKey = Format$(gDeals(i).CashflowDates(j), "yyyymmdd")
            On Error Resume Next
            allDates.Add gDeals(i).CashflowDates(j), dtKey
            On Error GoTo 0
        Next j
    Next i

    If allDates.Count = 0 Then
        ws.Cells(r, 1).Value = "No cashflow data found."
        Exit Sub
    End If

    ' Sort dates into an array
    Dim sortedDates() As Date
    ReDim sortedDates(1 To allDates.Count)
    For i = 1 To allDates.Count
        sortedDates(i) = allDates(i)
    Next i

    ' Bubble sort (it's fine, there won't be thousands of dates)
    Dim tmpDt As Date
    For i = 1 To UBound(sortedDates) - 1
        For j = i + 1 To UBound(sortedDates)
            If sortedDates(j) < sortedDates(i) Then
                tmpDt = sortedDates(i)
                sortedDates(i) = sortedDates(j)
                sortedDates(j) = tmpDt
            End If
        Next j
    Next i

    ' Headers: Date, then each deal, then Total
    ws.Cells(r, 1).Value = "Date"
    For i = 1 To gNumDeals
        ws.Cells(r, i + 1).Value = gDeals(i).DealName
    Next i
    ws.Cells(r, gNumDeals + 2).Value = "Net Cashflow"
    ws.Cells(r, gNumDeals + 3).Value = "Cumulative"
    FormatHeaderRow ws, r

    Dim headerRow As Long
    headerRow = r
    r = r + 1

    ' Fill data
    Dim dblRunningTotal As Double
    Dim dblPeriodTotal As Double

    Dim d As Long
    For d = 1 To UBound(sortedDates)
        ws.Cells(r, 1).Value = sortedDates(d)
        ws.Cells(r, 1).NumberFormat = "mm/dd/yyyy"

        dblPeriodTotal = 0

        For i = 1 To gNumDeals
            Dim dealCF As Double
            dealCF = 0

            For j = 1 To gDeals(i).NumCashflows
                If gDeals(i).CashflowDates(j) = sortedDates(d) Then
                    dealCF = dealCF + gDeals(i).CashflowAmounts(j)
                End If
            Next j

            If dealCF <> 0 Then
                ws.Cells(r, i + 1).Value = dealCF
            End If
            dblPeriodTotal = dblPeriodTotal + dealCF
        Next i

        ws.Cells(r, gNumDeals + 2).Value = dblPeriodTotal
        dblRunningTotal = dblRunningTotal + dblPeriodTotal
        ws.Cells(r, gNumDeals + 3).Value = dblRunningTotal

        ' Color negative (contributions) red
        Dim c As Long
        For c = 2 To gNumDeals + 3
            If IsNumeric(ws.Cells(r, c).Value) Then
                If ws.Cells(r, c).Value < 0 Then
                    ws.Cells(r, c).Font.Color = RGB(192, 0, 0)
                End If
            End If
        Next c

        r = r + 1
    Next d

    ' Summary row
    r = r + 1
    ws.Cells(r, 1).Value = "Deal Summary"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ws.Cells(r, 1).Value = "Deal"
    ws.Cells(r, 2).Value = "Called"
    ws.Cells(r, 3).Value = "Distributed"
    ws.Cells(r, 4).Value = "FMV"
    ws.Cells(r, 5).Value = "TVPI"
    ws.Cells(r, 6).Value = "IRR"
    ws.Cells(r, 7).Value = "Status"
    FormatHeaderRow ws, r
    r = r + 1

    For i = 1 To gNumDeals
        ws.Cells(r, 1).Value = gDeals(i).DealName
        ws.Cells(r, 2).Value = gDeals(i).CalledCapital
        ws.Cells(r, 3).Value = gDeals(i).TotalDistributions
        ws.Cells(r, 4).Value = gDeals(i).FMV
        ws.Cells(r, 5).Value = gDeals(i).DealMultiple
        ws.Cells(r, 5).NumberFormat = "0.00x"
        ws.Cells(r, 6).Value = gDeals(i).DealIRR
        ws.Cells(r, 6).NumberFormat = "0.00%"
        ws.Cells(r, 7).Value = IIf(gDeals(i).IsExited, "Exited", "Active")
        r = r + 1
    Next i

    Call FormatOutput(ws, headerRow)
End Sub

'
' PrintWaterfallDiagram
' Text-based waterfall visualization showing the flow of distributions
'
Public Sub PrintWaterfallDiagram(ByRef result As TWaterfallResult, _
                                  ByRef terms As TFundTerms)
    Dim ws As Worksheet
    Dim r As Long

    Set ws = GetOrCreateSheet(OUTPUT_SHEET_DIAGRAM)
    ws.Cells.Clear

    ' Use a monospaced font for the diagram
    ws.Cells.Font.Name = "Consolas"
    ws.Cells.Font.Size = 10

    r = 1
    ws.Cells(r, 1).Value = "WATERFALL DISTRIBUTION FLOW"
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 12
    r = r + 2

    Dim maxBarWidth As Long
    maxBarWidth = 50

    Dim maxVal As Double
    maxVal = result.TotalDistributable
    If maxVal = 0 Then maxVal = 1  ' avoid div/0

    ' Total distributable
    ws.Cells(r, 1).Value = "Total Distributable"
    ws.Cells(r, 2).Value = FormatCurrency2(result.TotalDistributable)
    ws.Cells(r, 3).Value = MakeBar(result.TotalDistributable, maxVal, maxBarWidth, "=")
    r = r + 1

    ws.Cells(r, 3).Value = String$(maxBarWidth, "-")
    r = r + 1

    ' ROC
    ws.Cells(r, 1).Value = "Return of Capital"
    ws.Cells(r, 2).Value = FormatCurrency2(result.ReturnOfCapital)
    ws.Cells(r, 3).Value = MakeBar(result.ReturnOfCapital, maxVal, maxBarWidth, "#")
    ws.Cells(r, 4).Value = Format$(result.ReturnOfCapital / maxVal, "0.0%")
    r = r + 1

    ' Preferred Return
    ws.Cells(r, 1).Value = "Preferred Return"
    ws.Cells(r, 2).Value = FormatCurrency2(result.PreferredReturn)
    ws.Cells(r, 3).Value = MakeBar(result.PreferredReturn, maxVal, maxBarWidth, "+")
    ws.Cells(r, 4).Value = Format$(result.PreferredReturn / maxVal, "0.0%")
    r = r + 1

    ' Catch-Up
    ws.Cells(r, 1).Value = "GP Catch-Up"
    ws.Cells(r, 2).Value = FormatCurrency2(result.CatchUp)
    ws.Cells(r, 3).Value = MakeBar(result.CatchUp, maxVal, maxBarWidth, ">")
    ws.Cells(r, 4).Value = Format$(result.CatchUp / maxVal, "0.0%")
    r = r + 1

    ' Carried Interest
    ws.Cells(r, 1).Value = "Carried Interest"
    ws.Cells(r, 2).Value = FormatCurrency2(result.CarriedInterest)
    ws.Cells(r, 3).Value = MakeBar(result.CarriedInterest, maxVal, maxBarWidth, "*")
    ws.Cells(r, 4).Value = Format$(result.CarriedInterest / maxVal, "0.0%")
    r = r + 1

    If result.ClawbackAmount > 0 Then
        ws.Cells(r, 1).Value = "Clawback"
        ws.Cells(r, 2).Value = "(" & FormatCurrency2(result.ClawbackAmount) & ")"
        ws.Cells(r, 3).Value = MakeBar(result.ClawbackAmount, maxVal, maxBarWidth, "X")
        ws.Cells(r, 2).Font.Color = RGB(192, 0, 0)
        r = r + 1
    End If

    r = r + 1
    ws.Cells(r, 3).Value = String$(maxBarWidth, "=")
    r = r + 1

    ' Final split
    ws.Cells(r, 1).Value = "LP Total"
    ws.Cells(r, 2).Value = FormatCurrency2(result.LPShare)
    ws.Cells(r, 3).Value = MakeBar(result.LPShare, maxVal, maxBarWidth, "L")
    If maxVal > 0 Then ws.Cells(r, 4).Value = Format$(result.LPShare / maxVal, "0.0%")
    r = r + 1

    ws.Cells(r, 1).Value = "GP Total"
    ws.Cells(r, 2).Value = FormatCurrency2(result.GPShare)
    ws.Cells(r, 3).Value = MakeBar(result.GPShare, maxVal, maxBarWidth, "G")
    If maxVal > 0 Then ws.Cells(r, 4).Value = Format$(result.GPShare / maxVal, "0.0%")
    r = r + 2

    ' Legend
    ws.Cells(r, 1).Value = "Legend:"
    ws.Cells(r, 1).Font.Italic = True
    r = r + 1
    ws.Cells(r, 1).Value = "  # = Return of Capital"
    ws.Cells(r + 1, 1).Value = "  + = Preferred Return"
    ws.Cells(r + 2, 1).Value = "  > = GP Catch-Up"
    ws.Cells(r + 3, 1).Value = "  * = Carried Interest"
    ws.Cells(r + 4, 1).Value = "  L = LP Distribution"
    ws.Cells(r + 5, 1).Value = "  G = GP Distribution"

    ' Autofit
    ws.Columns("A:D").AutoFit
    ws.Columns("C").ColumnWidth = maxBarWidth + 5
End Sub

' ============================================================================
' Formatting helpers
' ============================================================================

Public Sub FormatOutput(ByRef ws As Worksheet, ByVal headerRow As Long)
    ' Number formatting for dollar columns
    Dim lastRow As Long
    Dim lastCol As Long

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    ' Dollar format for numeric columns (skip column A and B if they're text)
    Dim c As Long, r As Long
    For c = 3 To lastCol
        For r = headerRow + 1 To lastRow
            If IsNumeric(ws.Cells(r, c).Value) And ws.Cells(r, c).Value <> 0 Then
                If ws.Cells(r, c).NumberFormat = "General" Then
                    ws.Cells(r, c).NumberFormat = "#,##0"
                End If
            End If
        Next r
    Next c

    ' Autofit columns
    ws.Columns("A:" & Chr$(64 + lastCol)).AutoFit

    ' Gridlines
    ws.Range(ws.Cells(headerRow, 1), ws.Cells(lastRow, lastCol)).Borders.LineStyle = xlContinuous
    ws.Range(ws.Cells(headerRow, 1), ws.Cells(lastRow, lastCol)).Borders.Weight = xlThin
End Sub

Private Sub FormatHeaderRow(ByRef ws As Worksheet, ByVal r As Long)
    Dim lastCol As Long
    lastCol = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column

    With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
        .Font.Bold = True
        .Interior.Color = RGB(68, 84, 106)  ' dark blue-gray
        .Font.Color = RGB(255, 255, 255)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With
End Sub

Private Function GetOrCreateSheet(ByVal strName As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(strName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = strName
    End If

    Set GetOrCreateSheet = ws
End Function

Private Function MakeBar(ByVal dblValue As Double, ByVal dblMax As Double, _
                          ByVal lngMaxWidth As Long, ByVal strChar As String) As String
    If dblMax = 0 Then
        MakeBar = ""
        Exit Function
    End If

    Dim barLen As Long
    barLen = CLng((dblValue / dblMax) * lngMaxWidth)

    If barLen < 1 And dblValue > 0 Then barLen = 1
    If barLen > lngMaxWidth Then barLen = lngMaxWidth

    MakeBar = "[" & String$(barLen, strChar) & String$(lngMaxWidth - barLen, " ") & "]"
End Function

Private Function FormatCurrency2(ByVal dblVal As Double) As String
    ' Format with commas, no decimals for large numbers
    If Abs(dblVal) >= 1000000 Then
        FormatCurrency2 = Format$(dblVal / 1000000, "#,##0.0") & "M"
    ElseIf Abs(dblVal) >= 1000 Then
        FormatCurrency2 = Format$(dblVal / 1000, "#,##0.0") & "K"
    Else
        FormatCurrency2 = Format$(dblVal, "#,##0")
    End If
End Function
