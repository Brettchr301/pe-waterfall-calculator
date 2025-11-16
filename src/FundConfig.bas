Attribute VB_Name = "FundConfig"
Option Explicit

' ============================================================================
' FundConfig.bas - Fund terms and configuration
' Reads fund parameters from the Config sheet and validates them.
' ============================================================================

' Defaults - these get overwritten by whatever's on the Config sheet
Public Const DEFAULT_HURDLE_RATE As Double = 0.08
Public Const DEFAULT_CARRY_RATE As Double = 0.2
Public Const DEFAULT_CATCHUP_PCT As Double = 1#       ' 100% catch-up is standard
Public Const DEFAULT_GP_COMMIT As Double = 0.02       ' 1-2% is typical
Public Const MAX_CARRY_TIERS As Integer = 5

Public Type TCarryTier
    Rate As Double          ' carry rate for this tier (e.g. 0.20)
    CeilingMultiple As Double   ' up to this TVPI multiple (0 = no ceiling)
End Type

Public Type TFundTerms
    FundName As String
    WaterfallType As String         ' "European" or "American"
    HurdleRate As Double
    CompoundingMethod As String     ' "Annual", "Quarterly", "Daily"
    CatchUpPct As Double            ' what % of profits go to GP during catch-up (usually 100% or 80%)
    GPCommitPct As Double           ' GP's commitment as % of fund
    CarryTiers() As TCarryTier
    NumCarryTiers As Integer
    FundSize As Double
    InceptionDate As Date
    TerminationDate As Date
    HasClawback As Boolean
End Type

' Module-level fund terms - loaded once, used everywhere
Public gFundTerms As TFundTerms

'
' LoadFundTerms - reads config from the Config sheet
' Expects a pretty specific layout (see README) but won't blow up
' if optional fields are missing
'
Public Sub LoadFundTerms()
    Dim wsConfig As Worksheet
    Dim i As Integer

    On Error GoTo ErrHandler

    Set wsConfig = ThisWorkbook.Worksheets("Config")

    With gFundTerms
        .FundName = Trim$(CStr(wsConfig.Range("B2").Value))
        .WaterfallType = Trim$(CStr(wsConfig.Range("B3").Value))

        ' Hurdle
        If IsNumeric(wsConfig.Range("B4").Value) Then
            .HurdleRate = CDbl(wsConfig.Range("B4").Value)
        Else
            .HurdleRate = DEFAULT_HURDLE_RATE
        End If

        ' Compounding
        .CompoundingMethod = Trim$(CStr(wsConfig.Range("B5").Value))
        If Len(.CompoundingMethod) = 0 Then .CompoundingMethod = "Annual"

        ' Catch-up
        If IsNumeric(wsConfig.Range("B6").Value) Then
            .CatchUpPct = CDbl(wsConfig.Range("B6").Value)
        Else
            .CatchUpPct = DEFAULT_CATCHUP_PCT
        End If

        ' GP commit
        If IsNumeric(wsConfig.Range("B7").Value) Then
            .GPCommitPct = CDbl(wsConfig.Range("B7").Value)
        Else
            .GPCommitPct = DEFAULT_GP_COMMIT
        End If

        ' Fund size (optional)
        If IsNumeric(wsConfig.Range("B14").Value) Then
            .FundSize = CDbl(wsConfig.Range("B14").Value)
        End If

        ' Dates (optional)
        If IsDate(wsConfig.Range("B15").Value) Then
            .InceptionDate = CDate(wsConfig.Range("B15").Value)
        End If
        If IsDate(wsConfig.Range("B16").Value) Then
            .TerminationDate = CDate(wsConfig.Range("B16").Value)
        End If

        ' Clawback
        .HasClawback = (UCase$(Trim$(CStr(wsConfig.Range("B17").Value))) = "YES" Or _
                        wsConfig.Range("B17").Value = True)

        ' --- Carry tiers ---
        ' Tiers start at row 8, each tier uses 2 rows (rate, ceiling)
        .NumCarryTiers = 0
        ReDim .CarryTiers(1 To MAX_CARRY_TIERS)

        Dim rowOffset As Integer
        For i = 1 To MAX_CARRY_TIERS
            rowOffset = 8 + (i - 1) * 2  ' rows 8-9, 10-11, 12-13

            If IsNumeric(wsConfig.Cells(rowOffset, 2).Value) And _
               wsConfig.Cells(rowOffset, 2).Value > 0 Then
                .NumCarryTiers = .NumCarryTiers + 1
                .CarryTiers(.NumCarryTiers).Rate = CDbl(wsConfig.Cells(rowOffset, 2).Value)

                ' Ceiling - blank means uncapped (last tier)
                If IsNumeric(wsConfig.Cells(rowOffset + 1, 2).Value) And _
                   wsConfig.Cells(rowOffset + 1, 2).Value > 0 Then
                    .CarryTiers(.NumCarryTiers).CeilingMultiple = CDbl(wsConfig.Cells(rowOffset + 1, 2).Value)
                Else
                    .CarryTiers(.NumCarryTiers).CeilingMultiple = 0  ' uncapped
                End If
            Else
                Exit For
            End If
        Next i

        ' If no tiers defined, use default
        If .NumCarryTiers = 0 Then
            .NumCarryTiers = 1
            .CarryTiers(1).Rate = DEFAULT_CARRY_RATE
            .CarryTiers(1).CeilingMultiple = 0
        End If
    End With

    ' Validate after loading
    Call ValidateTerms

    Exit Sub

ErrHandler:
    MsgBox "Error loading fund config: " & Err.Description & vbCrLf & _
           "Check that the Config sheet exists and has the right layout.", _
           vbExclamation, "Config Error"
End Sub

'
' ValidateTerms
' Basic sanity checks. Not exhaustive but catches the obvious stuff.
'
Public Sub ValidateTerms()
    Dim msgs As String

    With gFundTerms
        If .WaterfallType <> "European" And .WaterfallType <> "American" Then
            msgs = msgs & "- Waterfall type must be 'European' or 'American'" & vbCrLf
        End If

        If .HurdleRate < 0 Or .HurdleRate > 0.5 Then
            msgs = msgs & "- Hurdle rate looks wrong (" & Format$(.HurdleRate, "0.00%") & ")" & vbCrLf
        End If

        If .CatchUpPct < 0 Or .CatchUpPct > 1 Then
            msgs = msgs & "- Catch-up % should be between 0 and 1" & vbCrLf
        End If

        If .GPCommitPct < 0 Or .GPCommitPct > 0.1 Then
            msgs = msgs & "- GP commitment % seems off (" & Format$(.GPCommitPct, "0.00%") & ")" & vbCrLf
        End If

        ' Check carry tiers are in ascending order
        Dim i As Integer
        For i = 1 To .NumCarryTiers - 1
            If .CarryTiers(i).CeilingMultiple > 0 And _
               .CarryTiers(i + 1).CeilingMultiple > 0 And _
               .CarryTiers(i).CeilingMultiple >= .CarryTiers(i + 1).CeilingMultiple Then
                msgs = msgs & "- Carry tier ceilings should be in ascending order" & vbCrLf
                Exit For
            End If
        Next i

        ' Last tier should be uncapped
        If .NumCarryTiers > 1 And .CarryTiers(.NumCarryTiers).CeilingMultiple > 0 Then
            msgs = msgs & "- Warning: last carry tier has a ceiling. Usually the top tier is uncapped." & vbCrLf
        End If
    End With

    If Len(msgs) > 0 Then
        MsgBox "Fund terms validation:" & vbCrLf & vbCrLf & msgs, _
               vbExclamation, "Validation Warnings"
    End If
End Sub

' Quick helper to dump terms to the Immediate window for debugging
Public Sub DebugPrintTerms()
    With gFundTerms
        Debug.Print "=== Fund Terms ==="
        Debug.Print "Fund: " & .FundName
        Debug.Print "Type: " & .WaterfallType
        Debug.Print "Hurdle: " & Format$(.HurdleRate, "0.00%")
        Debug.Print "Compounding: " & .CompoundingMethod
        Debug.Print "Catch-up: " & Format$(.CatchUpPct, "0.00%")
        Debug.Print "GP Commit: " & Format$(.GPCommitPct, "0.00%")
        Debug.Print "Carry Tiers: " & .NumCarryTiers

        Dim i As Integer
        For i = 1 To .NumCarryTiers
            Debug.Print "  Tier " & i & ": " & Format$(.CarryTiers(i).Rate, "0.00%") & _
                        IIf(.CarryTiers(i).CeilingMultiple > 0, _
                            " up to " & Format$(.CarryTiers(i).CeilingMultiple, "0.0x"), _
                            " (uncapped)")
        Next i
    End With
End Sub
