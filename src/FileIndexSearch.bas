Attribute VB_Name = "FileIndexSearch"
Option Explicit

' ============================================================================
' FileIndexSearch.bas - the search half of the file index
'
' FileIndexHit() is a worksheet function. It sits in the "Hit" column of the
' index table and answers one question per file: given everything typed on
' the Search sheet, does this file match? The macros below then filter the
' table down to the rows that said yes.
'
' Search box rules (all of them optional, and they stack):
'   invoice 2024        both words must appear, anywhere in name or path
'   "final draft"       quoted = that exact phrase
'   report -draft       must have report, must NOT have draft
'   budget*q3           * and ? are wildcards
'
' Needs FileIndexBuilder.bas alongside it - import both.
' ============================================================================

' Parsed-query cache. Every row of the table calls the function with the same
' criteria, so parse once and reuse it a hundred thousand times.
Private mQryRaw(0 To 1) As String
Private mQryToks(0 To 1) As Variant
Private mQryInit(0 To 1) As Boolean
Private mQryWild(0 To 1) As Boolean

Private mExtRaw As String
Private mExtToks As Variant
Private mExtInit As Boolean


' ============================================================================
' The worksheet function
' ============================================================================

'
' FileIndexHit - "Yes" if this file matches every criterion that was filled
' in, "" if it does not. Empty criteria are ignored, so an empty Search sheet
' matches everything.
'
Public Function FileIndexHit(ByVal fileName As Variant, _
                             ByVal folderPath As Variant, _
                             ByVal dateModified As Variant, _
                             ByVal ext As Variant, _
                             ByVal sizeKB As Variant, _
                             ByVal query As Variant, _
                             ByVal folderTerm As Variant, _
                             ByVal extFilter As Variant, _
                             ByVal modFrom As Variant, _
                             ByVal modTo As Variant, _
                             ByVal minKB As Variant) As String

    On Error GoTo NoMatch

    ' cheapest tests first - most rows fall out here
    If FI_HasValue(minKB) Then
        If Not IsNumeric(sizeKB) Then GoTo NoMatch
        If CDbl(sizeKB) < CDbl(minKB) Then GoTo NoMatch
    End If

    If FI_HasValue(modFrom) Then
        If IsDate(modFrom) Then
            If Not IsDate(dateModified) Then GoTo NoMatch
            If CDbl(CDate(dateModified)) < CDbl(CDate(modFrom)) Then GoTo NoMatch
        End If
    End If

    If FI_HasValue(modTo) Then
        If IsDate(modTo) Then
            If Not IsDate(dateModified) Then GoTo NoMatch
            ' the whole of the "to" day counts
            If CDbl(CDate(dateModified)) >= CDbl(CDate(modTo)) + 1# Then GoTo NoMatch
        End If
    End If

    If FI_HasValue(extFilter) Then
        If Not FI_ExtAllowed(CStr(extFilter), LCase$(FI_Str(ext))) Then GoTo NoMatch
    End If

    If FI_HasValue(folderTerm) Then
        If Not FI_MatchTerms(FI_Str(folderPath), CStr(folderTerm), 1) Then GoTo NoMatch
    End If

    If FI_HasValue(query) Then
        If Not FI_MatchTerms(FI_Str(fileName) & " " & FI_Str(folderPath), CStr(query), 0) Then GoTo NoMatch
    End If

    FileIndexHit = "Yes"
    Exit Function

NoMatch:
    FileIndexHit = ""
End Function


' ============================================================================
' Matching
' ============================================================================

'
' FI_MatchTerms - every plain term must appear, every -term must not.
' slot just picks which parse cache to use (0 = main box, 1 = folder box).
'
Private Function FI_MatchTerms(ByVal haystack As String, ByVal query As String, _
                               ByVal slot As Long) As Boolean
    Dim toks As Variant
    Dim hLower As String
    Dim t As String
    Dim pat As String
    Dim i As Long
    Dim negate As Boolean
    Dim found As Boolean

    If Not mQryInit(slot) Or mQryRaw(slot) <> query Then
        mQryRaw(slot) = query
        mQryToks(slot) = FI_ParseQuery(query, mQryWild(slot))
        mQryInit(slot) = True
    End If

    toks = mQryToks(slot)
    If Not IsArray(toks) Then
        FI_MatchTerms = True
        Exit Function
    End If
    If UBound(toks) < LBound(toks) Then
        FI_MatchTerms = True
        Exit Function
    End If

    If mQryWild(slot) Then hLower = LCase$(haystack)

    For i = LBound(toks) To UBound(toks)
        t = toks(i)
        negate = (Left$(t, 1) = "-")
        pat = Mid$(t, 2)
        If Len(pat) > 0 Then
            If InStr(pat, "*") > 0 Or InStr(pat, "?") > 0 Then
                found = (hLower Like "*" & pat & "*")
            Else
                found = (InStr(1, haystack, pat, vbTextCompare) > 0)
            End If

            If negate Then
                If found Then Exit Function
            Else
                If Not found Then Exit Function
            End If
        End If
    Next i

    FI_MatchTerms = True
End Function

'
' FI_ParseQuery - split the box into terms, honouring "quoted phrases".
' Each token comes back as "+term" or "-term", already lower case.
' hasWild comes back True if any token uses a wildcard.
'
Private Function FI_ParseQuery(ByVal q As String, ByRef hasWild As Boolean) As Variant
    Dim out() As String
    Dim cur As String
    Dim ch As String
    Dim i As Long
    Dim n As Long
    Dim inQuote As Boolean
    Dim t As String
    Dim negate As Boolean

    hasWild = False
    q = Trim$(q)
    If Len(q) = 0 Then
        FI_ParseQuery = Array()
        Exit Function
    End If

    ReDim out(0 To Len(q))
    n = -1

    For i = 1 To Len(q)
        ch = Mid$(q, i, 1)
        If ch = """" Then
            inQuote = Not inQuote
        ElseIf (ch = " " Or ch = vbTab) And Not inQuote Then
            If Len(cur) > 0 Then
                n = n + 1
                out(n) = cur
                cur = ""
            End If
        Else
            cur = cur & ch
        End If
    Next i
    If Len(cur) > 0 Then
        n = n + 1
        out(n) = cur
    End If

    If n < 0 Then
        FI_ParseQuery = Array()
        Exit Function
    End If

    ReDim Preserve out(0 To n)
    For i = 0 To n
        t = LCase$(out(i))
        negate = False
        If Left$(t, 1) = "-" And Len(t) > 1 Then
            negate = True
            t = Mid$(t, 2)
        End If
        If InStr(t, "*") > 0 Or InStr(t, "?") > 0 Then
            hasWild = True
            t = Replace$(t, "[", "[[]")     ' Like treats [ as a set
        End If
        If negate Then
            out(i) = "-" & t
        Else
            out(i) = "+" & t
        End If
    Next i

    FI_ParseQuery = out
End Function

'
' FI_ExtAllowed - "pdf, xlsx" or "xls*" against one file's extension
'
Private Function FI_ExtAllowed(ByVal filterStr As String, ByVal ext As String) As Boolean
    Dim i As Long
    Dim t As String
    Dim s As String

    If Not mExtInit Or mExtRaw <> filterStr Then
        mExtRaw = filterStr
        s = LCase$(Trim$(filterStr))
        s = Replace$(s, ";", " ")
        s = Replace$(s, ",", " ")
        s = Replace$(s, "|", " ")
        s = Replace$(s, ".", " ")
        Do While InStr(s, "  ") > 0
            s = Replace$(s, "  ", " ")
        Loop
        mExtToks = Split(Trim$(s), " ")
        mExtInit = True
    End If

    If Not IsArray(mExtToks) Then Exit Function
    If UBound(mExtToks) < LBound(mExtToks) Then Exit Function

    For i = LBound(mExtToks) To UBound(mExtToks)
        t = mExtToks(i)
        If Len(t) > 0 Then
            If t = ext Then
                FI_ExtAllowed = True
                Exit Function
            End If
            If InStr(t, "*") > 0 Or InStr(t, "?") > 0 Then
                If ext Like t Then
                    FI_ExtAllowed = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

'
' FI_HasValue - did the user actually put something in that box
'
Private Function FI_HasValue(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function

    If VarType(v) = vbString Then
        FI_HasValue = (Len(Trim$(CStr(v))) > 0)
    ElseIf IsNumeric(v) Then
        FI_HasValue = (CDbl(v) <> 0)
    Else
        FI_HasValue = True
    End If
End Function

'
' FI_Str - CStr that survives blanks and error cells
'
Private Function FI_Str(ByVal v As Variant) As String
    On Error Resume Next
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    FI_Str = CStr(v)
    On Error GoTo 0
End Function


' ============================================================================
' Buttons and shortcuts
' ============================================================================

'
' SearchFileIndex - recalc the Hit column, filter to the matches, jump to them
' Ctrl+Shift+F
'
Public Sub SearchFileIndex()
    Dim lo As ListObject
    Dim wsSearch As Worksheet
    Dim fld As Long
    Dim total As Long
    Dim visible As Long
    Dim summary As String
    Dim prevScreen As Boolean

    ' Bring the index up to date first. Only folders whose timestamp has moved
    ' get read, so this is normally a moment - and it rebuilds the table when
    ' something actually changed, which is why we look the table up after.
    If FI_REFRESH_ON_SEARCH Then RefreshFileIndexQuiet

    Set lo = FI_FindTable()
    If lo Is Nothing Then
        MsgBox "There is no file index in this workbook yet." & vbCrLf & vbCrLf & _
               "Run BuildFileIndex first.", vbInformation, FI_TITLE
        Exit Sub
    End If

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    On Error Resume Next
    lo.ListColumns(FI_HDR_HIT).DataBodyRange.Calculate
    fld = lo.ListColumns(FI_HDR_HIT).Index
    Err.Clear
    On Error GoTo 0

    If fld = 0 Then
        Application.ScreenUpdating = prevScreen
        MsgBox "The index table has no '" & FI_HDR_HIT & "' column - rebuild the index.", _
               vbExclamation, FI_TITLE
        Exit Sub
    End If

    On Error Resume Next
    If Not lo.ShowAutoFilter Then lo.ShowAutoFilter = True
    lo.Range.AutoFilter Field:=fld, Criteria1:="Yes"
    Err.Clear
    On Error GoTo 0

    total = FI_RowCount(lo)
    visible = FI_VisibleCount(lo)
    summary = Format$(visible, "#,##0") & " of " & Format$(total, "#,##0") & " files match"

    Set wsSearch = FI_SearchSheet()
    On Error Resume Next
    If Not wsSearch Is Nothing Then wsSearch.Cells(FI_ROW_HITS, 2).Value = summary
    lo.Parent.Range("A2").Value = summary & FI_CriteriaEcho()
    lo.Parent.Activate
    ActiveWindow.ScrollRow = 1
    Err.Clear
    On Error GoTo 0

    Application.ScreenUpdating = prevScreen
End Sub

'
' ClearFileIndexSearch - empty the boxes and show every file again
' Ctrl+Shift+D
'
Public Sub ClearFileIndexSearch()
    Dim lo As ListObject
    Dim wsSearch As Worksheet
    Dim prevScreen As Boolean

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Set wsSearch = FI_SearchSheet()
    On Error Resume Next
    If Not wsSearch Is Nothing Then
        wsSearch.Range(wsSearch.Cells(FI_ROW_QUERY, 2), wsSearch.Cells(FI_ROW_MINKB, 2)).ClearContents
        wsSearch.Cells(FI_ROW_HITS, 2).Value = "Showing everything"
    End If
    Err.Clear

    Set lo = FI_FindTable()
    If Not lo Is Nothing Then
        If lo.ShowAutoFilter Then lo.AutoFilter.ShowAllData
        Err.Clear
        lo.ListColumns(FI_HDR_HIT).DataBodyRange.Calculate
        lo.Parent.Range("A2").Value = Format$(FI_RowCount(lo), "#,##0") & " files indexed"
        Err.Clear
    End If
    On Error GoTo 0

    Application.ScreenUpdating = prevScreen
End Sub

'
' OpenSelectedFile - open whatever the cursor is sitting on
'
Public Sub OpenSelectedFile()
    Dim p As String

    p = FI_PathAtCursor()
    If Len(p) = 0 Then Exit Sub

    On Error Resume Next
    ActiveWorkbook.FollowHyperlink Address:=p, NewWindow:=False
    If Err.Number <> 0 Then
        Err.Clear
        MsgBox "Could not open:" & vbCrLf & vbCrLf & p, vbExclamation, FI_TITLE
    End If
    On Error GoTo 0
End Sub

'
' RevealSelectedFile - open Explorer with the file highlighted
'
Public Sub RevealSelectedFile()
    Dim p As String

    p = FI_PathAtCursor()
    If Len(p) = 0 Then Exit Sub

    On Error Resume Next
    Shell "explorer.exe /select,""" & p & """", vbNormalFocus
    If Err.Number <> 0 Then
        Err.Clear
        MsgBox "Could not open Explorer for:" & vbCrLf & vbCrLf & p, vbExclamation, FI_TITLE
    End If
    On Error GoTo 0
End Sub


' ============================================================================
' Plumbing
' ============================================================================

'
' FI_FindTable - the index table, wherever it ended up
'
Private Function FI_FindTable() As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    If ActiveWorkbook Is Nothing Then Exit Function

    On Error Resume Next
    For Each ws In ActiveWorkbook.Worksheets
        Set lo = Nothing
        Set lo = ws.ListObjects(FI_TABLE)
        Err.Clear
        If Not lo Is Nothing Then
            Set FI_FindTable = lo
            Exit For
        End If
    Next ws
    On Error GoTo 0
End Function

Private Function FI_SearchSheet() As Worksheet
    If ActiveWorkbook Is Nothing Then Exit Function
    On Error Resume Next
    Set FI_SearchSheet = ActiveWorkbook.Worksheets(FI_SHEET_SEARCH)
    On Error GoTo 0
End Function

Private Function FI_RowCount(ByVal lo As ListObject) As Long
    On Error Resume Next
    If Not lo.DataBodyRange Is Nothing Then FI_RowCount = lo.DataBodyRange.Rows.Count
    On Error GoTo 0
End Function

Private Function FI_VisibleCount(ByVal lo As ListObject) As Long
    Dim rng As Range

    On Error Resume Next
    If lo.DataBodyRange Is Nothing Then Exit Function
    Set rng = lo.DataBodyRange.Columns(1).SpecialCells(xlCellTypeVisible)
    If Not rng Is Nothing Then FI_VisibleCount = rng.Cells.Count
    Err.Clear
    On Error GoTo 0
End Function

'
' FI_CriteriaEcho - short reminder of what is being filtered, for the banner
'
Private Function FI_CriteriaEcho() As String
    Dim ws As Worksheet
    Dim bits As String
    Dim v As String

    Set ws = FI_SearchSheet()
    If ws Is Nothing Then Exit Function

    On Error Resume Next
    v = Trim$(CStr(ws.Cells(FI_ROW_QUERY, 2).Value))
    If Len(v) > 0 Then bits = bits & " | words: " & v
    v = Trim$(CStr(ws.Cells(FI_ROW_FOLDER, 2).Value))
    If Len(v) > 0 Then bits = bits & " | folder: " & v
    v = Trim$(CStr(ws.Cells(FI_ROW_EXT, 2).Value))
    If Len(v) > 0 Then bits = bits & " | type: " & v
    v = Trim$(CStr(ws.Cells(FI_ROW_FROM, 2).Text))
    If Len(v) > 0 Then bits = bits & " | from: " & v
    v = Trim$(CStr(ws.Cells(FI_ROW_TO, 2).Text))
    If Len(v) > 0 Then bits = bits & " | to: " & v
    Err.Clear
    On Error GoTo 0

    FI_CriteriaEcho = bits
End Function

'
' FI_PathAtCursor - Full Path from the row the cursor is on
'
Private Function FI_PathAtCursor() As String
    Dim lo As ListObject
    Dim r As Long
    Dim c As Long

    Set lo = FI_FindTable()
    If lo Is Nothing Then Exit Function
    If ActiveCell Is Nothing Then Exit Function

    If Not ActiveCell.Parent Is lo.Parent Then
        MsgBox "Click a row on the '" & FI_SHEET_INDEX & "' sheet first.", _
               vbInformation, FI_TITLE
        Exit Function
    End If

    On Error Resume Next
    r = ActiveCell.Row
    c = lo.ListColumns(FI_HDR_FULLPATH).Range.Column
    If Err.Number <> 0 Or c = 0 Then
        Err.Clear
        Exit Function
    End If
    If r < FI_FIRST_DATA_ROW Then Exit Function

    FI_PathAtCursor = Trim$(CStr(lo.Parent.Cells(r, c).Value))
    Err.Clear
    On Error GoTo 0
End Function
