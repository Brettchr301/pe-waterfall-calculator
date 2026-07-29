Attribute VB_Name = "FileIndexCache"
Option Explicit

' ============================================================================
' FileIndexCache.bas - Access database behind the file index
'
' Holds two tables:
'
'   FolderState  one row per folder, with the folder's own timestamp. This is
'                what makes a refresh quick: Windows bumps a folder's
'                timestamp when a file inside it is added, deleted or renamed,
'                so a folder whose timestamp still matches the cache cannot
'                have gained or lost anything and does not need reading.
'
'   FileIndex    one row per file. Rows are replaced a whole folder at a time,
'                so there is no per-file diffing to get wrong.
'
' Everything is late bound (ADO / ADOX by CreateObject) so the modules import
' without needing any references ticked. If the Access engine is not
' installed, every function here fails quietly and the builder falls back to
' crawling the whole tree into the sheet like it always did.
'
' Needs FileIndexBuilder.bas and FileIndexSearch.bas alongside it.
' ============================================================================

' ADO constants - declared here because nothing is early bound
Private Const adOpenForwardOnly As Long = 0
Private Const adOpenKeyset As Long = 1
Private Const adLockReadOnly As Long = 1
Private Const adLockOptimistic As Long = 3
Private Const adCmdText As Long = 1

Public Const FI_CACHE_SCHEMA As String = "2"

' Commit in batches. One giant transaction trips the Jet lock ceiling
' ("file sharing lock count exceeded") somewhere north of 9500 rows.
Private Const COMMIT_EVERY As Long = 4000

Private mConn As Object
Private mWriter As Object
Private mDbPath As String
Private mInTrans As Boolean
Private mPending As Long
Private mWriteErrors As Long


' ============================================================================
' Opening and closing
' ============================================================================

'
' FICache_Open - connect to the cache, creating the file and the tables the
' first time. False means no cache is available; carry on without one.
'
Public Function FICache_Open(ByVal dbPath As String) As Boolean
    Dim fso As Object

    FICache_Close

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then Exit Function

    If Not fso.FileExists(dbPath) Then
        If Not FI_CreateDb(dbPath) Then Exit Function
    End If

    Set mConn = CreateObject("ADODB.Connection")
    If mConn Is Nothing Then Exit Function

    mConn.Open FI_ConnStr(dbPath)
    If Err.Number <> 0 Then
        Err.Clear
        Set mConn = Nothing
        Exit Function
    End If

    mDbPath = dbPath
    mWriteErrors = 0
    On Error GoTo 0

    If Not FI_EnsureSchema() Then
        FICache_Close
        Exit Function
    End If

    FICache_Open = True
End Function

Public Sub FICache_Close()
    On Error Resume Next
    If mInTrans Then
        mConn.CommitTrans
        mInTrans = False
    End If
    If Not mWriter Is Nothing Then
        mWriter.Close
        Set mWriter = Nothing
    End If
    If Not mConn Is Nothing Then
        mConn.Close
        Set mConn = Nothing
    End If
    mPending = 0
    Err.Clear
    On Error GoTo 0
End Sub

Public Function FICache_IsOpen() As Boolean
    FICache_IsOpen = Not (mConn Is Nothing)
End Function

Public Function FICache_Path() As String
    FICache_Path = mDbPath
End Function

Public Function FICache_WriteErrors() As Long
    FICache_WriteErrors = mWriteErrors
End Function

Private Function FI_ConnStr(ByVal dbPath As String) As String
    FI_ConnStr = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbPath & _
                 ";Persist Security Info=False;"
End Function

'
' FI_CreateDb - ADOX makes the empty .accdb. If ADOX is missing but Access
' itself is installed, use that instead.
'
Private Function FI_CreateDb(ByVal dbPath As String) As Boolean
    Dim cat As Object
    Dim acc As Object

    On Error Resume Next
    Set cat = CreateObject("ADOX.Catalog")
    If Not cat Is Nothing Then
        cat.Create FI_ConnStr(dbPath)
        If Err.Number = 0 Then
            Set cat = Nothing
            FI_CreateDb = True
            On Error GoTo 0
            Exit Function
        End If
        Err.Clear
        Set cat = Nothing
    End If

    Set acc = CreateObject("Access.Application")
    If Not acc Is Nothing Then
        acc.NewCurrentDatabase dbPath
        If Err.Number = 0 Then FI_CreateDb = True
        Err.Clear
        acc.CloseCurrentDatabase
        acc.Quit
        Set acc = Nothing
    End If

    Err.Clear
    On Error GoTo 0
End Function

'
' FI_EnsureSchema - create the tables, and start over if an older layout is
' sitting there from a previous version of these modules
'
Private Function FI_EnsureSchema() As Boolean
    On Error Resume Next

    If Not FI_TableExists("IndexMeta") Then
        mConn.Execute "CREATE TABLE IndexMeta (" & _
                      "MetaKey TEXT(60) NOT NULL CONSTRAINT pkMeta PRIMARY KEY, " & _
                      "MetaValue LONGTEXT)", , adCmdText
        If Err.Number <> 0 Then
            Err.Clear
            Exit Function
        End If
    End If

    If FICache_GetMeta("Schema") <> FI_CACHE_SCHEMA Then
        mConn.Execute "DROP TABLE FolderState", , adCmdText
        Err.Clear
        mConn.Execute "DROP TABLE FileIndex", , adCmdText
        Err.Clear
    End If

    If Not FI_TableExists("FolderState") Then
        mConn.Execute "CREATE TABLE FolderState (" & _
                      "FolderKey TEXT(200) NOT NULL CONSTRAINT pkFolder PRIMARY KEY, " & _
                      "FolderPath LONGTEXT, " & _
                      "FolderMod DATETIME, " & _
                      "FileCount LONG)", , adCmdText
        If Err.Number <> 0 Then
            Err.Clear
            Exit Function
        End If
    End If

    If Not FI_TableExists("FileIndex") Then
        mConn.Execute "CREATE TABLE FileIndex (" & _
                      "FolderKey TEXT(200), " & _
                      "FileName TEXT(255), " & _
                      "Ext TEXT(50), " & _
                      "FileType TEXT(30), " & _
                      "SizeKB DOUBLE, " & _
                      "Modified DATETIME, " & _
                      "Created DATETIME, " & _
                      "Depth LONG, " & _
                      "L1 TEXT(255), L2 TEXT(255), L3 TEXT(255), L4 TEXT(255), " & _
                      "FolderPath LONGTEXT, " & _
                      "FullPath LONGTEXT)", , adCmdText
        If Err.Number <> 0 Then
            Err.Clear
            Exit Function
        End If
        mConn.Execute "CREATE INDEX idxFolderKey ON FileIndex (FolderKey)", , adCmdText
        Err.Clear
    End If

    FICache_SetMeta "Schema", FI_CACHE_SCHEMA
    Err.Clear
    On Error GoTo 0
    FI_EnsureSchema = True
End Function

Private Function FI_TableExists(ByVal tableName As String) As Boolean
    Dim rs As Object

    On Error Resume Next
    Set rs = mConn.Execute("SELECT Count(*) FROM [" & tableName & "]", , adCmdText)
    FI_TableExists = (Err.Number = 0) And Not (rs Is Nothing)
    Err.Clear
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    On Error GoTo 0
End Function


' ============================================================================
' Reading what we already know
' ============================================================================

'
' FICache_LoadFolderMap - every cached folder key -> its stored timestamp,
' pulled in one go so the crawl can compare in memory
'
Public Function FICache_LoadFolderMap() As Object
    Dim rs As Object
    Dim d As Object
    Dim arr As Variant
    Dim i As Long

    Set d = CreateObject("Scripting.Dictionary")
    Set FICache_LoadFolderMap = d
    If mConn Is Nothing Then Exit Function

    On Error Resume Next
    Set rs = mConn.Execute("SELECT FolderKey, FolderMod FROM FolderState", , adCmdText)
    If rs Is Nothing Then
        Err.Clear
        Exit Function
    End If
    If Not rs.EOF Then arr = rs.GetRows()
    rs.Close
    Set rs = Nothing

    If IsArray(arr) Then
        For i = 0 To UBound(arr, 2)
            If Not IsNull(arr(0, i)) Then d(CStr(arr(0, i))) = arr(1, i)
        Next i
    End If
    Err.Clear
    On Error GoTo 0
End Function

Public Function FICache_FileCount() As Long
    Dim rs As Object

    If mConn Is Nothing Then Exit Function
    On Error Resume Next
    Set rs = mConn.Execute("SELECT Count(*) FROM FileIndex", , adCmdText)
    If Not rs Is Nothing Then
        If Not rs.EOF Then
            If Not IsNull(rs.Fields(0).Value) Then FICache_FileCount = CLng(rs.Fields(0).Value)
        End If
        rs.Close
    End If
    Err.Clear
    On Error GoTo 0
End Function

Public Function FICache_GetMeta(ByVal k As String) As String
    Dim rs As Object

    If mConn Is Nothing Then Exit Function
    On Error Resume Next
    Set rs = mConn.Execute("SELECT MetaValue FROM IndexMeta WHERE MetaKey='" & _
                           FI_Esc(k) & "'", , adCmdText)
    If Not rs Is Nothing Then
        If Not rs.EOF Then
            If Not IsNull(rs.Fields(0).Value) Then FICache_GetMeta = CStr(rs.Fields(0).Value)
        End If
        rs.Close
    End If
    Err.Clear
    On Error GoTo 0
End Function

Public Sub FICache_SetMeta(ByVal k As String, ByVal v As String)
    Dim n As Long

    If mConn Is Nothing Then Exit Sub
    On Error Resume Next
    mConn.Execute "UPDATE IndexMeta SET MetaValue='" & FI_Esc(v) & _
                  "' WHERE MetaKey='" & FI_Esc(k) & "'", n, adCmdText
    If Err.Number <> 0 Or n = 0 Then
        Err.Clear
        mConn.Execute "INSERT INTO IndexMeta (MetaKey, MetaValue) VALUES ('" & _
                      FI_Esc(k) & "','" & FI_Esc(v) & "')", , adCmdText
    End If
    Err.Clear
    On Error GoTo 0
End Sub


' ============================================================================
' Writing changes
' ============================================================================

'
' FICache_OpenWriter - an empty updatable recordset we can AddNew into all
' run long, rather than building an INSERT string per file (which would also
' mean escaping every apostrophe in every file name)
'
Public Function FICache_OpenWriter() As Boolean
    If mConn Is Nothing Then Exit Function

    On Error Resume Next
    Set mWriter = CreateObject("ADODB.Recordset")
    If mWriter Is Nothing Then Exit Function

    mWriter.Open "SELECT * FROM FileIndex WHERE 1=0", mConn, adOpenKeyset, _
                 adLockOptimistic, adCmdText
    If Err.Number <> 0 Then
        Err.Clear
        Set mWriter = Nothing
        Exit Function
    End If

    mConn.BeginTrans
    mInTrans = (Err.Number = 0)
    mPending = 0
    Err.Clear
    On Error GoTo 0

    FICache_OpenWriter = True
End Function

Public Sub FICache_CloseWriter()
    On Error Resume Next
    If mInTrans Then
        mConn.CommitTrans
        mInTrans = False
    End If
    If Not mWriter Is Nothing Then
        mWriter.Close
        Set mWriter = Nothing
    End If
    mPending = 0
    Err.Clear
    On Error GoTo 0
End Sub

'
' FICache_AddFile - vals is 1..13 in the staging order the sheet uses:
' FileName, Ext, Type, SizeKB, Modified, Created, Depth, L1-L4, FolderPath,
' FullPath
'
Public Sub FICache_AddFile(ByVal folderKey As String, ByRef vals As Variant)
    If mWriter Is Nothing Then Exit Sub

    On Error Resume Next
    mWriter.AddNew _
        Array("FolderKey", "FileName", "Ext", "FileType", "SizeKB", "Modified", _
              "Created", "Depth", "L1", "L2", "L3", "L4", "FolderPath", "FullPath"), _
        Array(folderKey, vals(1), Left$(CStr(vals(2)), 50), vals(3), _
              FI_Nz(vals(4)), FI_Nz(vals(5)), FI_Nz(vals(6)), vals(7), _
              vals(8), vals(9), vals(10), vals(11), vals(12), vals(13))
    mWriter.Update

    If Err.Number <> 0 Then
        Err.Clear
        mWriteErrors = mWriteErrors + 1
        mWriter.CancelUpdate
        Err.Clear
    End If

    mPending = mPending + 1
    If mPending >= COMMIT_EVERY Then FI_CommitBatch
    On Error GoTo 0
End Sub

Private Sub FI_CommitBatch()
    On Error Resume Next
    If mInTrans Then
        mConn.CommitTrans
        mInTrans = False
    End If
    mConn.BeginTrans
    mInTrans = (Err.Number = 0)
    mPending = 0
    Err.Clear
    On Error GoTo 0
End Sub

'
' FICache_ClearFolder - drop the cached file rows for one folder, ready for
' its current contents to be written back
'
Public Sub FICache_ClearFolder(ByVal folderKey As String)
    If mConn Is Nothing Then Exit Sub
    On Error Resume Next
    mConn.Execute "DELETE FROM FileIndex WHERE FolderKey='" & FI_Esc(folderKey) & "'", , adCmdText
    Err.Clear
    On Error GoTo 0
End Sub

'
' FICache_DropFolder - the folder itself is gone
'
Public Sub FICache_DropFolder(ByVal folderKey As String)
    If mConn Is Nothing Then Exit Sub
    On Error Resume Next
    mConn.Execute "DELETE FROM FileIndex WHERE FolderKey='" & FI_Esc(folderKey) & "'", , adCmdText
    Err.Clear
    mConn.Execute "DELETE FROM FolderState WHERE FolderKey='" & FI_Esc(folderKey) & "'", , adCmdText
    Err.Clear
    On Error GoTo 0
End Sub

'
' FICache_SaveFolder - remember this folder's timestamp so next time we can
' tell at a glance whether anything moved inside it
'
Public Sub FICache_SaveFolder(ByVal folderKey As String, ByVal folderPath As String, _
                              ByVal folderMod As Variant, ByVal fileCount As Long)
    Dim n As Long
    Dim modSql As String

    If mConn Is Nothing Then Exit Sub

    If IsDate(folderMod) Then
        modSql = "#" & Format$(CDate(folderMod), "yyyy\/mm\/dd hh:nn:ss") & "#"
    Else
        modSql = "Null"
    End If

    On Error Resume Next
    mConn.Execute "UPDATE FolderState SET FolderMod=" & modSql & _
                  ", FileCount=" & fileCount & _
                  " WHERE FolderKey='" & FI_Esc(folderKey) & "'", n, adCmdText
    If Err.Number <> 0 Or n = 0 Then
        Err.Clear
        mConn.Execute "INSERT INTO FolderState (FolderKey, FolderPath, FolderMod, FileCount) " & _
                      "VALUES ('" & FI_Esc(folderKey) & "','" & FI_Esc(folderPath) & "'," & _
                      modSql & "," & fileCount & ")", , adCmdText
    End If
    Err.Clear
    On Error GoTo 0
End Sub

'
' FICache_Reset - throw the lot away (root folder changed, or a full rebuild)
'
Public Sub FICache_Reset()
    If mConn Is Nothing Then Exit Sub
    On Error Resume Next
    mConn.Execute "DELETE FROM FileIndex", , adCmdText
    Err.Clear
    mConn.Execute "DELETE FROM FolderState", , adCmdText
    Err.Clear
    On Error GoTo 0
End Sub


' ============================================================================
' Cache -> worksheet
' ============================================================================

'
' FICache_LoadToSheet - dump every cached file into the staging block that
' starts at column A. Column order here has to match the staging order the
' builder uses. Returns how many rows landed.
'
Public Function FICache_LoadToSheet(ByVal ws As Worksheet, ByVal firstRow As Long) As Long
    Dim rs As Object
    Dim n As Long
    Dim r As Long
    Dim total As Long
    Const CHUNK As Long = 25000

    If mConn Is Nothing Then Exit Function

    On Error Resume Next
    Set rs = CreateObject("ADODB.Recordset")
    If rs Is Nothing Then Exit Function

    rs.Open "SELECT FileName, Ext, FileType, SizeKB, Modified, Created, Depth, " & _
            "L1, L2, L3, L4, FolderPath, FullPath FROM FileIndex", _
            mConn, adOpenForwardOnly, adLockReadOnly, adCmdText
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If

    r = firstRow
    Do While Not rs.EOF
        n = ws.Cells(r, 1).CopyFromRecordset(rs, CHUNK)
        If Err.Number <> 0 Then
            Err.Clear
            Exit Do
        End If
        If n <= 0 Then Exit Do
        r = r + n
        total = total + n
    Loop

    rs.Close
    Set rs = Nothing
    Err.Clear
    On Error GoTo 0

    FICache_LoadToSheet = total
End Function


' ============================================================================
' Housekeeping
' ============================================================================

'
' CompactFileIndexCache - Access files bloat as rows come and go. Run this
' occasionally if the .accdb starts looking fat.
'
Public Sub CompactFileIndexCache()
    Dim jro As Object
    Dim fso As Object
    Dim src As String
    Dim tmp As String
    Dim before As Double

    src = mDbPath
    If Len(src) = 0 Then src = FI_DefaultCachePath()

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then Exit Sub
    If Not fso.FileExists(src) Then
        MsgBox "No cache file at:" & vbCrLf & src, vbInformation, FI_TITLE
        Exit Sub
    End If

    FICache_Close
    before = fso.GetFile(src).Size

    tmp = src & ".compact"
    If fso.FileExists(tmp) Then fso.DeleteFile tmp, True
    Err.Clear

    Set jro = CreateObject("JRO.JetEngine")
    If jro Is Nothing Then
        MsgBox "Cannot compact - the JRO component is not available on this machine." & vbCrLf & _
               "Deleting the cache file and rebuilding does the same job.", vbInformation, FI_TITLE
        Exit Sub
    End If

    jro.CompactDatabase FI_ConnStr(src), FI_ConnStr(tmp)
    If Err.Number <> 0 Then
        Err.Clear
        If fso.FileExists(tmp) Then fso.DeleteFile tmp, True
        MsgBox "Compact failed. The cache is still usable.", vbExclamation, FI_TITLE
        Exit Sub
    End If

    fso.DeleteFile src, True
    fso.MoveFile tmp, src
    Err.Clear
    On Error GoTo 0

    MsgBox "Cache compacted." & vbCrLf & vbCrLf & _
           "Was " & Format$(before / 1048576#, "#,##0.0") & " MB, now " & _
           Format$(fso.GetFile(src).Size / 1048576#, "#,##0.0") & " MB.", _
           vbInformation, FI_TITLE
End Sub


' ============================================================================
' Bits and pieces
' ============================================================================

'
' FI_Esc - Access takes doubled apostrophes inside a quoted literal
'
Private Function FI_Esc(ByVal s As String) As String
    FI_Esc = Replace$(s, "'", "''")
End Function

'
' FI_Nz - blank becomes Null, which Access is happy to store in a
' DATETIME or a DOUBLE. Empty is not.
'
Private Function FI_Nz(ByVal v As Variant) As Variant
    If IsEmpty(v) Then
        FI_Nz = Null
    ElseIf VarType(v) = vbString Then
        If Len(v) = 0 Then FI_Nz = Null Else FI_Nz = v
    Else
        FI_Nz = v
    End If
End Function
