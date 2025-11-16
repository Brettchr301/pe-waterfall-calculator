Attribute VB_Name = "WaterfallEngine"
Option Explicit

' ============================================================================
' WaterfallEngine.bas - Core waterfall distribution calculation
' v2 - Refactored from single-module version. Split out deal loading into
'       DealTracker and output formatting into OutputBuilder.
'
' Handles both European (whole-fund) and American (deal-by-deal) waterfall
' structures. The math here follows standard PE LPA waterfall provisions.
' ============================================================================

' Results structure for a single waterfall pass
Private Type TWaterfallResult
    TotalDistributable As Double
    ReturnOfCapital As Double
    PreferredReturn As Double
    CatchUp As Double
    CarriedInterest As Double
    LPShare As Double
    GPShare As Double
    GPCarryByTier() As Double       ' carry earned at each tier
    ClawbackAmount As Double
    FundIRR As Double
    FundTVPI As Double
    FundDPI As Double
    FundRVPI As Double
End Type

' Deal-level waterfall results (for American style)
Private Type TDealWaterfallResult
    DealName As String
    CalledCapital As Double
    Distributable As Double
    ROC As Double
    PrefReturn As Double
    CatchUp As Double
    Carry As Double
    LPAmount As Double
    GPAmount As Double
End Type

'
' CalculateWaterfall - MAIN ENTRY POINT
' Call this from a button or Alt+F8
'
Public Sub CalculateWaterfall()
    Dim startTime As Double
    startTime = Timer

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo Cleanup

    ' Load config
    Call FundConfig.LoadFundTerms

    ' Load deal data
    Call DealTracker.LoadDeals

    If gNumDeals = 0 Then
        MsgBox "No deals loaded. Check the Deals sheet.", vbExclamation
        GoTo Cleanup
    End If

    ' Run the appropriate waterfall
    Dim result As TWaterfallResult
    ReDim result.GPCarryByTier(1 To gFundTerms.NumCarryTiers)

    If gFundTerms.WaterfallType = "European" Then
        result = CalcEuropeanWaterfall()
    ElseIf gFundTerms.WaterfallType = "American" Then
        result = CalcAmericanWaterfall()
    Else
        MsgBox "Unknown waterfall type: " & gFundTerms.WaterfallType, vbCritical
        GoTo Cleanup
    End If

    ' Calculate fund metrics
    Call CalcFundMetrics(result)

    ' Build output
    Call OutputBuilder.BuildDistributionSchedule(result, gFundTerms)
    Call OutputBuilder.BuildCashflowSummary
    Call OutputBuilder.PrintWaterfallDiagram(result, gFundTerms)

    Application.StatusBar = "Waterfall complete - " & Format$(Timer - startTime, "0.0") & "s"

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

' ============================================================================
' EUROPEAN WATERFALL (whole-fund)
'
' All deals are aggregated. Distributions flow through the waterfall at the
' fund level, not per-deal.
'
' Tier 1: Return of contributed capital to all partners (pro rata)
' Tier 2: Preferred return on contributed capital
' Tier 3: GP catch-up until GP has received carried interest %
' Tier 4: Carried interest split (may have multiple tiers/hurdles)
' ============================================================================
Private Function CalcEuropeanWaterfall() As TWaterfallResult
    Dim res As TWaterfallResult
    ReDim res.GPCarryByTier(1 To gFundTerms.NumCarryTiers)

    ' Aggregate across all deals
    Dim dblTotalCalled As Double
    Dim dblTotalDistributions As Double
    Dim dblTotalFMV As Double
    Dim i As Long

    For i = 1 To gNumDeals
        dblTotalCalled = dblTotalCalled + gDeals(i).CalledCapital
        dblTotalDistributions = dblTotalDistributions + gDeals(i).TotalDistributions
        dblTotalFMV = dblTotalFMV + gDeals(i).FMV
    Next i

    ' Total value available for distribution
    res.TotalDistributable = dblTotalDistributions + dblTotalFMV
    Dim remaining As Double
    remaining = res.TotalDistributable

    ' --- Tier 1: Return of Capital ---
    If remaining >= dblTotalCalled Then
        res.ReturnOfCapital = dblTotalCalled
    Else
        res.ReturnOfCapital = remaining
    End If
    remaining = remaining - res.ReturnOfCapital

    If remaining <= 0 Then GoTo CalcShares

    ' --- Tier 2: Preferred Return ---
    Dim dblPrefDue As Double
    dblPrefDue = CalcPreferredReturn(dblTotalCalled, gFundTerms.HurdleRate, _
                                      gFundTerms.CompoundingMethod)

    If remaining >= dblPrefDue Then
        res.PreferredReturn = dblPrefDue
    Else
        res.PreferredReturn = remaining
    End If
    remaining = remaining - res.PreferredReturn

    If remaining <= 0 Then GoTo CalcShares

    ' --- Tier 3: GP Catch-Up ---
    ' GP receives CatchUpPct of profits until GP's total share equals
    ' CarryRate / (1 - CarryRate) * LP's preferred return
    ' This ensures GP ends up with exactly CarryRate of total profits above the hurdle
    res.CatchUp = CalcCatchUp(res.PreferredReturn, remaining, _
                               gFundTerms.CarryTiers(1).Rate, gFundTerms.CatchUpPct)
    remaining = remaining - res.CatchUp

    If remaining <= 0 Then GoTo CalcShares

    ' --- Tier 4: Carried Interest (may be multi-tier) ---
    Dim dblTotalCarry As Double
    dblTotalCarry = CalcCarriedInterest(remaining, dblTotalCalled, _
                                         res.ReturnOfCapital + res.PreferredReturn + res.CatchUp, _
                                         res.GPCarryByTier)
    res.CarriedInterest = dblTotalCarry
    remaining = remaining - dblTotalCarry

CalcShares:
    ' GP share = catch-up + carry + pro-rata GP commitment share of ROC and pref
    Dim gpPct As Double
    gpPct = gFundTerms.GPCommitPct

    res.GPShare = (res.ReturnOfCapital * gpPct) + _
                  (res.PreferredReturn * gpPct) + _
                  res.CatchUp + _
                  res.CarriedInterest

    res.LPShare = res.TotalDistributable - res.GPShare

    ' Clawback check (at termination, does GP owe money back?)
    If gFundTerms.HasClawback Then
        res.ClawbackAmount = CalcClawback(res, dblTotalCalled, dblTotalDistributions)
        If res.ClawbackAmount > 0 Then
            res.GPShare = res.GPShare - res.ClawbackAmount
            res.LPShare = res.LPShare + res.ClawbackAmount
        End If
    End If

    CalcEuropeanWaterfall = res
End Function

' ============================================================================
' AMERICAN WATERFALL (deal-by-deal)
'
' Each deal runs through its own waterfall independently. GP can receive
' carry on winning deals even if other deals are underwater. Clawback
' provisions are critical here to true-up at fund termination.
' ============================================================================
Private Function CalcAmericanWaterfall() As TWaterfallResult
    Dim fundResult As TWaterfallResult
    ReDim fundResult.GPCarryByTier(1 To gFundTerms.NumCarryTiers)

    Dim dealResults() As TDealWaterfallResult
    ReDim dealResults(1 To gNumDeals)

    Dim i As Long
    Dim dblTotalCalled As Double
    Dim dblTotalDistributions As Double
    Dim remaining As Double

    ' Run waterfall for each deal independently
    For i = 1 To gNumDeals
        With dealResults(i)
            .DealName = gDeals(i).DealName
            .CalledCapital = gDeals(i).CalledCapital
            .Distributable = gDeals(i).TotalDistributions + gDeals(i).FMV

            remaining = .Distributable

            ' ROC
            If remaining >= .CalledCapital Then
                .ROC = .CalledCapital
            Else
                .ROC = remaining
            End If
            remaining = remaining - .ROC

            ' Pref
            If remaining > 0 Then
                Dim dealPref As Double
                dealPref = CalcPreferredReturn(.CalledCapital, gFundTerms.HurdleRate, _
                                                gFundTerms.CompoundingMethod)
                If remaining >= dealPref Then
                    .PrefReturn = dealPref
                Else
                    .PrefReturn = remaining
                End If
                remaining = remaining - .PrefReturn
            End If

            ' Catch-up
            If remaining > 0 Then
                .CatchUp = CalcCatchUp(.PrefReturn, remaining, _
                                        gFundTerms.CarryTiers(1).Rate, gFundTerms.CatchUpPct)
                remaining = remaining - .CatchUp
            End If

            ' Carry - for deal-by-deal we typically just use the base carry rate
            ' TODO: consider whether multi-tier carry makes sense at deal level
            If remaining > 0 Then
                .Carry = remaining * gFundTerms.CarryTiers(1).Rate
                remaining = remaining - .Carry
            End If

            ' LP/GP split
            Dim gpPct As Double
            gpPct = gFundTerms.GPCommitPct
            .GPAmount = (.ROC * gpPct) + (.PrefReturn * gpPct) + .CatchUp + .Carry
            .LPAmount = .Distributable - .GPAmount
        End With

        dblTotalCalled = dblTotalCalled + gDeals(i).CalledCapital
        dblTotalDistributions = dblTotalDistributions + gDeals(i).TotalDistributions
    Next i

    ' Aggregate deal results to fund level
    For i = 1 To gNumDeals
        fundResult.ReturnOfCapital = fundResult.ReturnOfCapital + dealResults(i).ROC
        fundResult.PreferredReturn = fundResult.PreferredReturn + dealResults(i).PrefReturn
        fundResult.CatchUp = fundResult.CatchUp + dealResults(i).CatchUp
        fundResult.CarriedInterest = fundResult.CarriedInterest + dealResults(i).Carry
        fundResult.GPShare = fundResult.GPShare + dealResults(i).GPAmount
        fundResult.LPShare = fundResult.LPShare + dealResults(i).LPAmount
        fundResult.TotalDistributable = fundResult.TotalDistributable + dealResults(i).Distributable
    Next i

    ' --- Netting / Clawback ---
    ' In American waterfalls, the GP may have received carry on early winners
    ' while later deals lost money. The clawback ensures the GP doesn't keep
    ' carry that exceeds what they'd get under a whole-fund calc.
    If gFundTerms.HasClawback Then
        ' Calculate what GP would have gotten under European approach
        Dim euroResult As TWaterfallResult
        ReDim euroResult.GPCarryByTier(1 To gFundTerms.NumCarryTiers)
        euroResult = CalcEuropeanWaterfall()

        ' If deal-by-deal carry exceeds whole-fund carry, GP owes the difference
        Dim excessCarry As Double
        excessCarry = fundResult.CarriedInterest - euroResult.CarriedInterest

        If excessCarry > 0 Then
            fundResult.ClawbackAmount = excessCarry
            fundResult.GPShare = fundResult.GPShare - excessCarry
            fundResult.LPShare = fundResult.LPShare + excessCarry
            fundResult.CarriedInterest = fundResult.CarriedInterest - excessCarry
        End If
    End If

    ' Store deal-level results for output
    ' (using a module-level array so OutputBuilder can access it)
    Call StoreDealResults(dealResults)

    CalcAmericanWaterfall = fundResult
End Function

' ============================================================================
' PREFERRED RETURN CALCULATION
'
' Compounds the hurdle rate on contributed capital. The compounding method
' matters a lot - daily vs annual can make a meaningful difference on
' large funds over several years.
' ============================================================================
Private Function CalcPreferredReturn(ByVal dblCapital As Double, _
                                      ByVal dblRate As Double, _
                                      ByVal strCompounding As String) As Double
    ' We need to figure out the time period. Use inception to today (or termination)
    Dim dtStart As Date
    Dim dtEnd As Date
    Dim dblYears As Double

    If gFundTerms.InceptionDate > 0 Then
        dtStart = gFundTerms.InceptionDate
    Else
        ' fallback: use earliest cashflow date across all deals
        dtStart = GetEarliestCashflowDate()
        If dtStart = 0 Then dtStart = DateSerial(2020, 1, 1) ' last resort
    End If

    If gFundTerms.TerminationDate > 0 Then
        dtEnd = gFundTerms.TerminationDate
    Else
        dtEnd = Date
    End If

    dblYears = (dtEnd - dtStart) / 365.25

    If dblYears <= 0 Then
        CalcPreferredReturn = 0
        Exit Function
    End If

    Dim dblAccrued As Double

    Select Case UCase$(strCompounding)
        Case "DAILY"
            ' A = P(1 + r/365)^(365*t) - P
            dblAccrued = dblCapital * ((1 + dblRate / 365) ^ (365 * dblYears)) - dblCapital

        Case "QUARTERLY"
            ' A = P(1 + r/4)^(4*t) - P
            dblAccrued = dblCapital * ((1 + dblRate / 4) ^ (4 * dblYears)) - dblCapital

        Case "ANNUAL"
            ' A = P(1 + r)^t - P
            dblAccrued = dblCapital * ((1 + dblRate) ^ dblYears) - dblCapital

        Case Else
            ' default to annual
            dblAccrued = dblCapital * ((1 + dblRate) ^ dblYears) - dblCapital
    End Select

    CalcPreferredReturn = dblAccrued
End Function

' ============================================================================
' GP CATCH-UP
'
' After LPs receive their preferred return, GP gets CatchUpPct of the next
' dollars until GP's cumulative share equals CarryRate of total profits.
'
' Math: GP needs to "catch up" so that GP carry = carryRate * totalProfit
' The catch-up amount = prefReturn * carryRate / (1 - carryRate)
' (assuming 100% catch-up; if partial, adjust accordingly)
' ============================================================================
Private Function CalcCatchUp(ByVal dblPrefReturn As Double, _
                              ByVal dblRemaining As Double, _
                              ByVal dblCarryRate As Double, _
                              ByVal dblCatchUpPct As Double) As Double

    If dblCatchUpPct <= 0 Or dblCarryRate <= 0 Then
        CalcCatchUp = 0
        Exit Function
    End If

    ' Full catch-up amount needed
    Dim dblCatchUpNeeded As Double

    If dblCatchUpPct >= 1# Then
        ' 100% catch-up: all profits to GP until GP has carryRate/(1-carryRate) * pref
        ' This ensures GP gets exactly carryRate of total profits above hurdle
        dblCatchUpNeeded = dblPrefReturn * dblCarryRate / (1 - dblCarryRate)
    Else
        ' Partial catch-up (e.g. 80/20 during catch-up)
        ' GP gets dblCatchUpPct of each dollar; need to solve for X where:
        ' X * dblCatchUpPct = carryRate * (pref + X)
        ' X = carryRate * pref / (dblCatchUpPct - carryRate)
        If dblCatchUpPct > dblCarryRate Then
            dblCatchUpNeeded = dblCarryRate * dblPrefReturn / (dblCatchUpPct - dblCarryRate)
        Else
            ' catch-up % <= carry rate means catch-up never completes
            ' GP just gets CatchUpPct of everything remaining
            dblCatchUpNeeded = dblRemaining
        End If
    End If

    ' Can't exceed what's available
    If dblCatchUpNeeded > dblRemaining Then
        CalcCatchUp = dblRemaining
    Else
        CalcCatchUp = dblCatchUpNeeded
    End If
End Function

' ============================================================================
' CARRIED INTEREST (multi-tier)
'
' After catch-up, remaining profits are split LP/GP. The carry rate can
' increase at higher return multiples:
'   e.g. 20% carry up to 2.0x, 25% from 2.0x-3.0x, 30% above 3.0x
'
' The tier ceilings are expressed as TVPI multiples on called capital.
' ============================================================================
Private Function CalcCarriedInterest(ByVal dblRemaining As Double, _
                                      ByVal dblCalledCapital As Double, _
                                      ByVal dblAlreadyDistributed As Double, _
                                      ByRef tierCarry() As Double) As Double

    Dim dblTotalCarry As Double
    Dim dblTotalValue As Double
    Dim dblCurrentMultiple As Double
    Dim i As Integer

    dblTotalValue = dblAlreadyDistributed  ' value already distributed (ROC + pref + catch-up)

    For i = 1 To gFundTerms.NumCarryTiers
        If dblRemaining <= 0 Then Exit For

        Dim dblTierCeiling As Double
        Dim dblTierRoom As Double

        If gFundTerms.CarryTiers(i).CeilingMultiple > 0 And dblCalledCapital > 0 Then
            ' How much total value gets us to this tier's ceiling
            dblTierCeiling = gFundTerms.CarryTiers(i).CeilingMultiple * dblCalledCapital
            dblTierRoom = dblTierCeiling - dblTotalValue

            If dblTierRoom <= 0 Then
                ' We're already past this tier's ceiling, move to next
                GoTo NextTier
            End If

            If dblRemaining <= dblTierRoom Then
                ' All remaining falls within this tier
                tierCarry(i) = dblRemaining * gFundTerms.CarryTiers(i).Rate
                dblTotalCarry = dblTotalCarry + tierCarry(i)
                dblTotalValue = dblTotalValue + dblRemaining
                dblRemaining = dblRemaining - dblRemaining  ' = 0
            Else
                ' Part in this tier, rest goes to next
                tierCarry(i) = dblTierRoom * gFundTerms.CarryTiers(i).Rate
                dblTotalCarry = dblTotalCarry + tierCarry(i)
                dblTotalValue = dblTotalValue + dblTierRoom
                dblRemaining = dblRemaining - dblTierRoom
            End If
        Else
            ' No ceiling (last tier) - all remaining profits at this rate
            tierCarry(i) = dblRemaining * gFundTerms.CarryTiers(i).Rate
            dblTotalCarry = dblTotalCarry + tierCarry(i)
            dblRemaining = 0
        End If

NextTier:
    Next i

    CalcCarriedInterest = dblTotalCarry
End Function

' ============================================================================
' CLAWBACK
'
' At fund termination, check if cumulative carry paid to GP exceeds what
' they would have received if all distributions were made at once.
'
' The clawback ensures GP doesn't keep excess carry from early winners
' when later deals underperform. Common in American-style waterfalls.
'
' Typically capped so GP doesn't have to return more than carry received
' (net of taxes - though we don't model the tax gross-up here)
' ============================================================================
Private Function CalcClawback(ByRef result As TWaterfallResult, _
                               ByVal dblTotalCalled As Double, _
                               ByVal dblTotalDistributions As Double) As Double

    ' What GP is entitled to on an aggregate basis
    Dim dblAggProfit As Double
    dblAggProfit = result.TotalDistributable - dblTotalCalled

    If dblAggProfit <= 0 Then
        ' Fund lost money overall - GP shouldn't have received any carry
        CalcClawback = result.CarriedInterest + result.CatchUp
        Exit Function
    End If

    ' Recalc what GP carry should be on aggregate profits
    Dim dblAggPref As Double
    dblAggPref = CalcPreferredReturn(dblTotalCalled, gFundTerms.HurdleRate, _
                                      gFundTerms.CompoundingMethod)

    Dim dblProfitAbovePref As Double
    dblProfitAbovePref = dblAggProfit - dblAggPref

    If dblProfitAbovePref <= 0 Then
        ' Haven't cleared the hurdle on aggregate - all carry is excess
        CalcClawback = result.CarriedInterest + result.CatchUp
        Exit Function
    End If

    ' What GP should have received
    Dim dblEntitledCatchUp As Double
    dblEntitledCatchUp = CalcCatchUp(dblAggPref, dblProfitAbovePref, _
                                      gFundTerms.CarryTiers(1).Rate, gFundTerms.CatchUpPct)

    Dim dblEntitledCarry As Double
    Dim dblRemainingAfterCatchup As Double
    dblRemainingAfterCatchup = dblProfitAbovePref - dblEntitledCatchUp

    If dblRemainingAfterCatchup > 0 Then
        Dim tierCarry() As Double
        ReDim tierCarry(1 To gFundTerms.NumCarryTiers)
        dblEntitledCarry = CalcCarriedInterest(dblRemainingAfterCatchup, dblTotalCalled, _
                                                dblTotalCalled + dblAggPref + dblEntitledCatchUp, _
                                                tierCarry)
    End If

    Dim dblTotalEntitled As Double
    dblTotalEntitled = dblEntitledCatchUp + dblEntitledCarry

    Dim dblTotalReceived As Double
    dblTotalReceived = result.CatchUp + result.CarriedInterest

    ' Clawback is the excess
    If dblTotalReceived > dblTotalEntitled Then
        CalcClawback = dblTotalReceived - dblTotalEntitled
    Else
        CalcClawback = 0
    End If
End Function

' ============================================================================
' Fund-level metrics
' ============================================================================
Private Sub CalcFundMetrics(ByRef result As TWaterfallResult)
    Dim dblTotalCalled As Double
    Dim dblTotalDist As Double
    Dim dblTotalFMV As Double
    Dim i As Long

    For i = 1 To gNumDeals
        dblTotalCalled = dblTotalCalled + gDeals(i).CalledCapital
        dblTotalDist = dblTotalDist + gDeals(i).TotalDistributions
        dblTotalFMV = dblTotalFMV + gDeals(i).FMV
    Next i

    ' TVPI = Total Value / Paid-In Capital
    If dblTotalCalled > 0 Then
        result.FundTVPI = (dblTotalDist + dblTotalFMV) / dblTotalCalled
    End If

    ' DPI = Distributions / Paid-In Capital (realized only)
    If dblTotalCalled > 0 Then
        result.FundDPI = dblTotalDist / dblTotalCalled
    End If

    ' RVPI = Residual Value / Paid-In Capital (unrealized)
    If dblTotalCalled > 0 Then
        result.FundRVPI = dblTotalFMV / dblTotalCalled
    End If

    ' Fund IRR from aggregated cashflows
    Dim cfDates() As Date
    Dim cfAmounts() As Double
    Dim nCF As Long

    nCF = DealTracker.GetFundCashflows(cfDates, cfAmounts)

    If nCF > 0 Then
        ' Add terminal value if there's unrealized FMV
        If dblTotalFMV > 0 Then
            Dim newN As Long
            newN = nCF + 1
            ReDim Preserve cfDates(1 To newN)
            ReDim Preserve cfAmounts(1 To newN)
            cfDates(newN) = Date
            cfAmounts(newN) = dblTotalFMV
            nCF = newN
        End If

        result.FundIRR = CalcXIRRFromArrays(cfAmounts, cfDates, nCF)
    End If
End Sub

' Wrapper for XIRR since the one in DealTracker is Private
' TODO: refactor - should move XIRR to a shared utility module instead of duplicating
' Left over from when this was all one file
Private Function CalcXIRRFromArrays(ByRef amounts() As Double, ByRef dates() As Date, _
                                     ByVal nCF As Long) As Double
    Dim dblRate As Double
    Dim dblNPV As Double
    Dim dblDeriv As Double
    Dim i As Long
    Dim iter As Long
    Dim dblYearFrac As Double
    Dim dblGuess As Double

    dblRate = 0.1

    For iter = 1 To 1000
        dblNPV = 0#
        dblDeriv = 0#

        For i = 1 To nCF
            dblYearFrac = (dates(i) - dates(1)) / 365.25

            If (1 + dblRate) <= 0 And dblYearFrac <> Int(dblYearFrac) Then
                CalcXIRRFromArrays = -999
                Exit Function
            End If

            dblNPV = dblNPV + amounts(i) / ((1 + dblRate) ^ dblYearFrac)

            If dblYearFrac > 0 Then
                dblDeriv = dblDeriv - dblYearFrac * amounts(i) / ((1 + dblRate) ^ (dblYearFrac + 1))
            End If
        Next i

        If Abs(dblDeriv) < 0.00000001 Then
            CalcXIRRFromArrays = -999
            Exit Function
        End If

        dblGuess = dblRate - dblNPV / dblDeriv
        If Abs(dblGuess - dblRate) < 0.0000001 Then
            CalcXIRRFromArrays = dblGuess
            Exit Function
        End If

        dblRate = dblGuess
        If dblRate < -0.99 Then dblRate = -0.99
        If dblRate > 100 Then dblRate = 100
    Next iter

    CalcXIRRFromArrays = -999
End Function

' Helper
Private Function GetEarliestCashflowDate() As Date
    Dim dtMin As Date
    Dim i As Long

    dtMin = Date ' default to today

    For i = 1 To gNumDeals
        If gDeals(i).NumCashflows > 0 Then
            If gDeals(i).CashflowDates(1) < dtMin Then
                dtMin = gDeals(i).CashflowDates(1)
            End If
        ElseIf gDeals(i).InceptionDate > 0 And gDeals(i).InceptionDate < dtMin Then
            dtMin = gDeals(i).InceptionDate
        End If
    Next i

    GetEarliestCashflowDate = dtMin
End Function

' Module-level storage for deal results (American waterfall)
Private mDealResults() As TDealWaterfallResult
Private mNumDealResults As Long

Private Sub StoreDealResults(ByRef results() As TDealWaterfallResult)
    mDealResults = results
    mNumDealResults = gNumDeals
End Sub

' Public accessor for OutputBuilder
Public Function GetDealWaterfallResults(ByRef outResults() As TDealWaterfallResult) As Long
    If mNumDealResults > 0 Then
        outResults = mDealResults
        GetDealWaterfallResults = mNumDealResults
    Else
        GetDealWaterfallResults = 0
    End If
End Function
