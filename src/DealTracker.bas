Attribute VB_Name = "DealTracker"
Option Explicit

' ============================================================================
' DealTracker.bas - Deal-level data and return calculations
' v2 - Split out from WaterfallEngine. Handles data loading, cashflow mgmt,
'       and deal-level return calcs (IRR, TVPI).
' ============================================================================

Public Type TDeal
    DealName As String
    CommittedCapital As Double
    CalledCapital As Double          ' total capital called to date
    ReturnedCapital As Double        ' capital returned (not profit distributions)
    TotalDistributions As Double     ' all distributions (capital + profit)
    FMV As Double                    ' current fair market value / unrealized
    InceptionDate As Date
    ExitDate As Date
    IsExited As Boolean
    Sector As String                 ' optional
    DealIRR As Double
    DealMultiple As Double           ' TVPI

    ' cashflow arrays for IRR calc
    CashflowDates() As Date
    CashflowAmounts() As Double
    NumCashflows As Long
End Type

' Array of all deals
Public gDeals() As TDeal
Public gNumDeals As Long

'
' LoadDeals
' Pulls deal data from the Deals sheet. Expects headers in row 1.
' Columns: A=DealName, B=Committed, C=Called, D=ReturnedCapital,
'          E=TotalDistributions, F=FMV, G=InceptionDate, H=ExitDate, I=Sector
'
Public Sub LoadDeals()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long

    On Error GoTo ErrHandler

    Set ws = ThisWorkbook.Worksheets("Deals")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No deals found on the Deals sheet.", vbExclamation
        Exit Sub
    End If

    gNumDeals = lastRow - 1  ' minus header
    ReDim gDeals(1 To gNumDeals)

    For i = 1 To gNumDeals
        With gDeals(i)
            .DealName = Trim$(CStr(ws.Cells(i + 1, 1).Value))
            .CommittedCapital = CDbl(ws.Cells(i + 1, 2).Value)
            .CalledCapital = CDbl(ws.Cells(i + 1, 3).Value)
            .ReturnedCapital = CDbl(ws.Cells(i + 1, 4).Value)
            .TotalDistributions = CDbl(ws.Cells(i + 1, 5).Value)
            .FMV = CDbl(ws.Cells(i + 1, 6).Value)

            If IsDate(ws.Cells(i + 1, 7).Value) Then
                .InceptionDate = CDate(ws.Cells(i + 1, 7).Value)
            End If

            If IsDate(ws.Cells(i + 1, 8).Value) Then
                .ExitDate = CDate(ws.Cells(i + 1, 8).Value)
                .IsExited = True
            Else
                .IsExited = False
            End If

            .Sector = Trim$(CStr(ws.Cells(i + 1, 9).Value))
        End With
    Next i

    ' Load cashflows for each deal
    For i = 1 To gNumDeals
        Call LoadDealCashflows gDeals(i)
    Next i

    ' Calc returns
    Call CalcDealLevelReturns

    Exit Sub

ErrHandler:
    MsgBox "Error loading deals at row " & (i + 1) & ": " & Err.Description, vbCritical
End Sub

'
' LoadDealCashflows - reads from the Cashflows sheet for a specific deal
' Cashflows sheet: A=DealName, B=Date, C=Amount (negative=contributions, positive=distributions)
'
Private Sub LoadDealCashflows(ByRef deal As TDeal)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim cnt As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Cashflows")
    On Error GoTo 0

    If ws Is Nothing Then Exit Sub

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    ' first pass: count matching rows
    cnt = 0
    For r = 2 To lastRow
        If Trim$(CStr(ws.Cells(r, 1).Value)) = deal.DealName Then
            cnt = cnt + 1
        End If
    Next r

    If cnt = 0 Then Exit Sub

    deal.NumCashflows = cnt
    ReDim deal.CashflowDates(1 To cnt)
    ReDim deal.CashflowAmounts(1 To cnt)

    ' second pass: load em
    cnt = 0
    For r = 2 To lastRow
        If Trim$(CStr(ws.Cells(r, 1).Value)) = deal.DealName Then
            cnt = cnt + 1
            deal.CashflowDates(cnt) = CDate(ws.Cells(r, 2).Value)
            deal.CashflowAmounts(cnt) = CDbl(ws.Cells(r, 3).Value)
        End If
    Next r

    ' Sort by date (bubble sort - fine for deal-level cashflows, rarely more than ~50 rows)
    Dim j As Long
    Dim tmpDate As Date
    Dim tmpAmt As Double
    For r = 1 To cnt - 1
        For j = r + 1 To cnt
            If deal.CashflowDates(j) < deal.CashflowDates(r) Then
                tmpDate = deal.CashflowDates(r)
                deal.CashflowDates(r) = deal.CashflowDates(j)
                deal.CashflowDates(j) = tmpDate
                tmpAmt = deal.CashflowAmounts(r)
                deal.CashflowAmounts(r) = deal.CashflowAmounts(j)
                deal.CashflowAmounts(j) = tmpAmt
            End If
        Next j
    Next r
End Sub

' Returns cashflow arrays for a specific deal by name
' Caller needs to handle the case where the deal isn't found
Public Function GetDealCashflows(ByVal strDealName As String, _
                                  ByRef outDates() As Date, _
                                  ByRef outAmounts() As Double) As Long
    Dim i As Long

    For i = 1 To gNumDeals
        If gDeals(i).DealName = strDealName Then
            If gDeals(i).NumCashflows > 0 Then
                outDates = gDeals(i).CashflowDates
                outAmounts = gDeals(i).CashflowAmounts
                GetDealCashflows = gDeals(i).NumCashflows
            Else
                GetDealCashflows = 0
            End If
            Exit Function
        End If
    Next i

    GetDealCashflows = -1  ' deal not found
End Function

'
' CalcDealLevelReturns
' Computes IRR and TVPI for each deal
'
Public Sub CalcDealLevelReturns()
    Dim i As Long
    Dim dblTotalInvested As Double

    For i = 1 To gNumDeals
        With gDeals(i)
            ' TVPI = (Distributions + Unrealized) / Called Capital
            If .CalledCapital > 0 Then
                .DealMultiple = (.TotalDistributions + .FMV) / .CalledCapital
            Else
                .DealMultiple = 0
            End If

            ' IRR from cashflows
            If .NumCashflows > 0 Then
                ' If unrealized value remains, add it as a terminal cashflow
                Dim cfDates() As Date
                Dim cfAmounts() As Double
                Dim nCF As Long

                If .IsExited Then
                    cfDates = .CashflowDates
                    cfAmounts = .CashflowAmounts
                    nCF = .NumCashflows
                Else
                    ' add FMV as terminal value
                    nCF = .NumCashflows + 1
                    ReDim cfDates(1 To nCF)
                    ReDim cfAmounts(1 To nCF)

                    Dim k As Long
                    For k = 1 To .NumCashflows
                        cfDates(k) = .CashflowDates(k)
                        cfAmounts(k) = .CashflowAmounts(k)
                    Next k

                    cfDates(nCF) = Date  ' use today for unrealized
                    cfAmounts(nCF) = .FMV
                End If

                .DealIRR = CalcXIRR(cfAmounts, cfDates, nCF)
            End If
        End With
    Next i
End Sub

'
' UpdateNAV - recalculates deal NAV after a distribution event
' Used during waterfall calc when distributions reduce unrealized value
'
Public Sub UpdateNAV(ByVal lngDealIndex As Long, ByVal dblDistribution As Double)
    If lngDealIndex < 1 Or lngDealIndex > gNumDeals Then Exit Sub

    With gDeals(lngDealIndex)
        .TotalDistributions = .TotalDistributions + dblDistribution

        ' Reduce FMV by the distribution amount (can't go below zero)
        .FMV = .FMV - dblDistribution
        If .FMV < 0 Then .FMV = 0

        ' Recalc multiple
        If .CalledCapital > 0 Then
            .DealMultiple = (.TotalDistributions + .FMV) / .CalledCapital
        End If
    End With
End Sub

' XIRR using Newton-Raphson
' Standard implementation - negative CFs are investments, positive are returns
Private Function CalcXIRR(ByRef amounts() As Double, ByRef dates() As Date, _
                          ByVal nCF As Long) As Double
    Dim dblGuess As Double
    Dim dblRate As Double
    Dim dblNPV As Double
    Dim dblDeriv As Double
    Dim i As Long
    Dim iter As Long
    Dim dblYearFrac As Double

    Const MAX_ITER As Long = 1000
    Const TOLERANCE As Double = 0.0000001

    dblRate = 0.1  ' initial guess of 10%

    For iter = 1 To MAX_ITER
        dblNPV = 0#
        dblDeriv = 0#

        For i = 1 To nCF
            dblYearFrac = (dates(i) - dates(1)) / 365.25

            If (1 + dblRate) <= 0 And dblYearFrac <> Int(dblYearFrac) Then
                ' can't raise negative number to fractional power
                CalcXIRR = -999
                Exit Function
            End If

            dblNPV = dblNPV + amounts(i) / ((1 + dblRate) ^ dblYearFrac)

            If dblYearFrac > 0 Then
                dblDeriv = dblDeriv - dblYearFrac * amounts(i) / ((1 + dblRate) ^ (dblYearFrac + 1))
            End If
        Next i

        If Abs(dblDeriv) < 0.00000001 Then
            CalcXIRR = -999  ' derivative too small, can't converge
            Exit Function
        End If

        dblGuess = dblRate - dblNPV / dblDeriv

        If Abs(dblGuess - dblRate) < TOLERANCE Then
            CalcXIRR = dblGuess
            Exit Function
        End If

        dblRate = dblGuess

        ' guard against divergence
        If dblRate < -0.99 Then dblRate = -0.99
        If dblRate > 100 Then dblRate = 100
    Next iter

    CalcXIRR = -999  ' didn't converge
End Function

' Get aggregate fund-level cashflows across all deals
' Returns count of cashflows, fills output arrays
Public Function GetFundCashflows(ByRef outDates() As Date, _
                                  ByRef outAmounts() As Double) As Long
    Dim totalCFs As Long
    Dim i As Long, j As Long, idx As Long

    ' Count total
    totalCFs = 0
    For i = 1 To gNumDeals
        totalCFs = totalCFs + gDeals(i).NumCashflows
    Next i

    If totalCFs = 0 Then
        GetFundCashflows = 0
        Exit Function
    End If

    ReDim outDates(1 To totalCFs)
    ReDim outAmounts(1 To totalCFs)

    idx = 0
    For i = 1 To gNumDeals
        For j = 1 To gDeals(i).NumCashflows
            idx = idx + 1
            outDates(idx) = gDeals(i).CashflowDates(j)
            outAmounts(idx) = gDeals(i).CashflowAmounts(j)
        Next j
    Next i

    ' Sort by date
    Dim tmpD As Date
    Dim tmpA As Double
    For i = 1 To totalCFs - 1
        For j = i + 1 To totalCFs
            If outDates(j) < outDates(i) Then
                tmpD = outDates(i): outDates(i) = outDates(j): outDates(j) = tmpD
                tmpA = outAmounts(i): outAmounts(i) = outAmounts(j): outAmounts(j) = tmpA
            End If
        Next j
    Next i

    GetFundCashflows = totalCFs
End Function
