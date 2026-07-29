Attribute VB_Name = "FileIndexBuilder"
Option Explicit

' ============================================================================
' FileIndexBuilder.bas - "Google for your file server", in a worksheet
'
' Walks a root folder and every folder underneath it and writes one row per
' file into a formatted Excel table: name, a link that opens the document, a
' link that opens its folder, the dates, and the folder branch split into
' L1-L4 columns so you can filter to a branch.
'
' The index is cached in an Access database, so a refresh only reads the
' folders that have actually changed since last time. See CACHE_PATH below
' and docs/FILE_INDEX.md.
'
' Entry points (Alt+F8):
'   BuildFileIndex        build it, or refresh it if a cache is already there
'   RefreshFileIndex      changed folders only - this is the quick one
'   RebuildFileIndexFull  ignore the cache and read everything again
'   ChooseIndexFolder     point it at a different root folder
'
' Import all three modules - FileIndexBuilder, FileIndexSearch,
' FileIndexCache. They reference each other.
'
' Windows Excel only (Scripting.FileSystemObject).
' ============================================================================

' ---- Where to index. Put your folder here and it never asks. --------------
' e.g. "\\fileserver\Deals"  or  "C:\Users\me\OneDrive\Funds"
' Leave it blank to use the folder typed on the Search sheet, and to be
' prompted the first time.
Private Const ROOT_FOLDER As String = ""

' ---- Where the cache lives. Blank = next to this workbook, called ---------
' FileIndexCache.accdb. Put it on a share and several people can read the
' same cache, but only one at a time should refresh it.
Private Const CACHE_PATH As String = ""

' ---- Settings. Change these, then rebuild. --------------------------------
Private Const USE_CACHE As Boolean = True           ' False = always full crawl
Private Const DEEP_VERIFY As Boolean = False        ' True = re-read every folder
Private Const MAX_DEPTH As Long = 0                 ' 0 = go all the way down
Private Const INCLUDE_HIDDEN As Boolean = False     ' hidden / system files
Private Const FOLLOW_JUNCTIONS As Boolean = False   ' reparse points - can loop
Private Const SKIP_FOLDER_NAMES As String = "$RECYCLE.BIN|System Volume Information|node_modules|.git|.svn|__pycache__"
Private Const SKIP_EXTENSIONS As String = "tmp"
Private Const BUFFER_ROWS As Long = 2000            ' rows per sheet write
Private Const MAX_SKIP_LOG As Long = 5000

' Refresh the index automatically when you hit Search. Because only changed
' folders get read this is usually a second or two - but if your tree is huge
' or on the far end of a VPN, set this to False and use the Refresh button.
Public Const FI_REFRESH_ON_SEARCH As Boolean = True

' ---- Names shared with the other two modules ------------------------------
Public Const FI_TITLE As String = "File Index"
Public Const FI_SHEET_INDEX As String = "File Index"
Public Const FI_SHEET_SEARCH As String = "Search"
Public Const FI_SHEET_LOG As String = "Index Log"
Public Const FI_TABLE As String = "tblFiles"
Public Const FI_HDR_HIT As String = "Hit"
Public Const FI_HDR_FULLPATH As String = "Full Path"

' ---- Search sheet layout (labels in column A, inputs in column B) ---------
Public Const FI_ROW_QUERY As Long = 5
Public Const FI_ROW_FOLDER As Long = 7
Public Const FI_ROW_EXT As Long = 9
Public Const FI_ROW_FROM As Long = 11
Public Const FI_ROW_TO As Long = 13
Public Const FI_ROW_MINKB As Long = 15
Public Const FI_ROW_ROOT As Long = 18
Public Const FI_ROW_FILES As Long = 19
Public Const FI_ROW_BUILT As Long = 20
Public Const FI_ROW_HITS As Long = 21
Public Const FI_ROW_CACHE As Long = 22
Public Const FI_ROW_LASTRUN As Long = 23

' ---- Index sheet layout ---------------------------------------------------
Public Const FI_HEADER_ROW As Long = 3
Public Const FI_FIRST_DATA_ROW As Long = 4
Private Const FI_MAX_ROW As Long = 1048576

' Final column positions
Public Const FI_COL_NAME As Long = 1
Public Const FI_COL_OPENFILE As Long = 2
Public Const FI_COL_OPENFOLDER As Long = 3
Public Const FI_COL_EXT As Long = 4
Public Const FI_COL_TYPE As Long = 5
Public Const FI_COL_SIZE As Long = 6
Public Const FI_COL_MODIFIED As Long = 7
Public Const FI_COL_CREATED As Long = 8
Public Const FI_COL_DEPTH As Long = 9
Public Const FI_COL_L1 As Long = 10
Public Const FI_COL_L2 As Long = 11
Public Const FI_COL_L3 As Long = 12
Public Const FI_COL_L4 As Long = 13
Public Const FI_COL_RELPATH As Long = 14
Public Const FI_COL_FULLPATH As Long = 15
Public Const FI_COL_YEAR As Long = 16
Public Const FI_COL_AGE As Long = 17
Public Const FI_COL_HIT As Long = 18
Public Const FI_COL_COUNT As Long = 18

' Staging block. Rows land here first - as one contiguous slab, which is what
' lets the cache dump straight out of Access with CopyFromRecordset - then
' two columns get inserted for the links. The order below must match the
' SELECT in FICache_LoadToSheet.
Public Const FI_STG_COUNT As Long = 13
Private Const FI_STG_NAME As Long = 1
Private Const FI_STG_EXT As Long = 2
Private Const FI_STG_TYPE As Long = 3
Private Const FI_STG_SIZE As Long = 4
Private Const FI_STG_MODIFIED As Long = 5
Private Const FI_STG_CREATED As Long = 6
Private Const FI_STG_DEPTH As Long = 7
Private Const FI_STG_L1 As Long = 8
Private Const FI_STG_L2 As Long = 9
Private Const FI_STG_L3 As Long = 10
Private Const FI_STG_L4 As Long = 11
Private Const FI_STG_RELPATH As Long = 12
Private Const FI_STG_FULLPATH As Long = 13

Private Type TFolderCtx
    FullPath As String
    RelPath As String
    Depth As Long
    L1 As String
    L2 As String
    L3 As String
    L4 As String
End Type

' ---- Run state ------------------------------------------------------------
Private mBuf() As Variant
Private mBufRows As Long
Private mNextRow As Long
Private mSheet As Worksheet
Private mSkipped As Collection
Private mUseCache As Boolean
Private mFileCount As Long
Private mFolderCount As Long
Private mFoldersRead As Long
Private mFoldersSkipped As Long
Private mFoldersDropped As Long
Private mLimitHit As Boolean
Private mCancelled As Boolean
Private mToday As Double


' ============================================================================
' Entry points
' ============================================================================

'
' BuildFileIndex - build it, or bring it up to date if a cache already exists
'
Public Sub BuildFileIndex()
    Dim rootPath As String

    rootPath = FI_ResolveRoot(True)
    If Len(rootPath) = 0 Then Exit Sub
    BuildFileIndexFor rootPath, False, False
End Sub

'
' RefreshFileIndex - changed folders only. The quick one.
'
Public Sub RefreshFileIndex()
    Dim rootPath As String

    rootPath = FI_ResolveRoot(True)
    If Len(rootPath) = 0 Then Exit Sub
    BuildFileIndexFor rootPath, False, False
End Sub

'
' RebuildFileIndexFull - forget the cache and read every folder again. Use
' this if something looks stale, or after a big reorganisation.
'
Public Sub RebuildFileIndexFull()
    Dim rootPath As String

    rootPath = FI_ResolveRoot(True)
    If Len(rootPath) = 0 Then Exit Sub
    BuildFileIndexFor rootPath, True, False
End Sub

'
' ChooseIndexFolder - point the whole thing somewhere else
'
Public Sub ChooseIndexFolder()
    Dim ws As Worksheet
    Dim newRoot As String

    newRoot = FI_PickFolder()
    If Len(newRoot) = 0 Then Exit Sub

    If Len(ROOT_FOLDER) > 0 Then
        MsgBox "ROOT_FOLDER is set in the code, so that wins over anything picked here." & _
               vbCrLf & vbCrLf & "Edit ROOT_FOLDER at the top of FileIndexBuilder to change it.", _
               vbExclamation, FI_TITLE
        Exit Sub
    End If

    Set ws = FI_GetSheet(ActiveWorkbook, FI_SHEET_SEARCH)
    If ws Is Nothing Then Set ws = FI_EnsureSearchSheet(ActiveWorkbook)
    ws.Cells(FI_ROW_ROOT, 2).Value = newRoot

    BuildFileIndexFor newRoot, True, False
End Sub

'
' RefreshFileIndexQuiet - what the Search button calls. No dialogs, and it
' does not touch the sheet at all when nothing has changed.
'
Public Sub RefreshFileIndexQuiet()
    Dim rootPath As String

    rootPath = FI_ResolveRoot(False)
    If Len(rootPath) = 0 Then Exit Sub
    BuildFileIndexFor rootPath, False, True
End Sub

'
' FI_ResolveRoot - the constant wins, then the Search sheet, then ask
'
Private Function FI_ResolveRoot(ByVal allowPrompt As Boolean) As String
    Dim ws As Worksheet
    Dim p As String

    If Len(Trim$(ROOT_FOLDER)) > 0 Then
        FI_ResolveRoot = Trim$(ROOT_FOLDER)
        Exit Function
    End If

    Set ws = FI_GetSheet(ActiveWorkbook, FI_SHEET_SEARCH)
    If Not ws Is Nothing Then p = Trim$(CStr(ws.Cells(FI_ROW_ROOT, 2).Value))
    If Len(p) > 0 Then
        FI_ResolveRoot = p
        Exit Function
    End If

    If allowPrompt Then FI_ResolveRoot = FI_PickFolder()
End Function

'
' FI_DefaultCachePath - beside the workbook unless CACHE_PATH says otherwise
'
Public Function FI_DefaultCachePath() As String
    Dim base As String

    If Len(Trim$(CACHE_PATH)) > 0 Then
        FI_DefaultCachePath = Trim$(CACHE_PATH)
        Exit Function
    End If

    On Error Resume Next
    If Not ActiveWorkbook Is Nothing Then base = ActiveWorkbook.Path
    On Error GoTo 0
    If Len(base) = 0 Then base = Environ$("TEMP")
    If Len(base) = 0 Then base = "C:"

    If Right$(base, 1) = "\" Then
        FI_DefaultCachePath = base & "FileIndexCache.accdb"
    Else
        FI_DefaultCachePath = base & "\FileIndexCache.accdb"
    End If
End Function


' ============================================================================
' The build
' ============================================================================

Public Sub BuildFileIndexFor(ByVal rootPath As String, _
                             Optional ByVal forceFull As Boolean = False, _
                             Optional ByVal quiet As Boolean = False)
    Dim wb As Workbook
    Dim wsIndex As Worksheet
    Dim wsSearch As Worksheet
    Dim fso As Object
    Dim seen As Object
    Dim cachedFolders As Object
    Dim seenFolders As Object
    Dim stack As Collection
    Dim fldr As Object
    Dim ctx As TFolderCtx
    Dim curPath As String
    Dim folderKey As String
    Dim folderMod As Variant
    Dim changed As Boolean
    Dim alreadySeen As Boolean
    Dim useSeen As Boolean
    Dim skipCount As Long
    Dim lastRow As Long
    Dim reload As Boolean
    Dim k As Variant
    Dim n As Long
    Dim t0 As Double
    Dim elapsed As Double
    Dim errMsg As String
    Dim msg As String
    Dim prevCalc As Long
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim prevCancel As Long

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set seen = CreateObject("Scripting.Dictionary")
    On Error GoTo 0

    If fso Is Nothing Then
        MsgBox "Could not start the Windows scripting engine." & vbCrLf & vbCrLf & _
               "This macro needs Scripting.FileSystemObject, which is Windows only.", _
               vbCritical, FI_TITLE
        Exit Sub
    End If

    If Not fso.FolderExists(rootPath) Then
        If Not quiet Then
            MsgBox "That folder does not exist, or you cannot reach it:" & vbCrLf & vbCrLf & _
                   rootPath, vbExclamation, FI_TITLE
        End If
        Exit Sub
    End If
    rootPath = fso.GetFolder(rootPath).Path
    useSeen = Not (seen Is Nothing)

    t0 = Timer
    mToday = CDbl(Date)
    mFileCount = 0
    mFolderCount = 0
    mFoldersRead = 0
    mFoldersSkipped = 0
    mFoldersDropped = 0
    mLimitHit = False
    mCancelled = False
    mBufRows = 0
    Set mSkipped = New Collection

    prevCalc = Application.Calculation
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevCancel = Application.EnableCancelKey

    On Error GoTo ErrHandler
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Set wsSearch = FI_EnsureSearchSheet(wb)
    FI_DefineNames wb, wsSearch

    ' ---- open the cache, and decide whether it is still usable -----------
    mUseCache = False
    If USE_CACHE Then
        mUseCache = FICache_Open(FI_DefaultCachePath())
    End If

    If mUseCache Then
        If FICache_GetMeta("Root") <> LCase$(rootPath) Then forceFull = True
        If FICache_GetMeta("Building") = "1" Then forceFull = True   ' last run died
        If forceFull Then
            FICache_Reset
            FICache_SetMeta "Root", LCase$(rootPath)
        End If
        FICache_SetMeta "Building", "1"
        Set cachedFolders = FICache_LoadFolderMap()
        Set seenFolders = CreateObject("Scripting.Dictionary")
        If Not FICache_OpenWriter() Then mUseCache = False
    End If

    ' ---- no cache: stream straight into the sheet as we go ---------------
    If Not mUseCache Then
        Set wsIndex = FI_ResetIndexSheet(wb)
        Set mSheet = wsIndex
        mNextRow = FI_FIRST_DATA_ROW
        ReDim mBuf(1 To BUFFER_ROWS, 1 To FI_STG_COUNT)
    End If

    ' ---- walk ------------------------------------------------------------
    Set stack = New Collection
    stack.Add rootPath

    Do While stack.Count > 0
        curPath = CStr(stack(stack.Count))
        stack.Remove stack.Count

        ' VBA's And is not short circuit, so this has to nest
        alreadySeen = False
        If useSeen Then
            If seen.Exists(LCase$(curPath)) Then
                alreadySeen = True      ' a junction pointed back at us
            Else
                seen.Add LCase$(curPath), 1
            End If
        End If

        If Not alreadySeen Then
            Set fldr = Nothing
            If FI_TryGetFolder(fso, curPath, fldr) Then
                mFolderCount = mFolderCount + 1

                ctx.FullPath = curPath
                ctx.RelPath = FI_RelPath(curPath, rootPath)
                ctx.Depth = FI_Depth(ctx.RelPath)
                FI_SplitLevels ctx

                If mUseCache Then
                    folderKey = FI_Key(curPath)
                    seenFolders(folderKey) = 1
                    folderMod = FI_FolderStamp(fldr)

                    changed = True
                    If Not forceFull And Not DEEP_VERIFY Then
                        If cachedFolders.Exists(folderKey) Then
                            changed = Not FI_SameStamp(cachedFolders(folderKey), folderMod)
                        End If
                    End If

                    If changed Then
                        ' after a Reset there is nothing to clear, and 50k
                        ' pointless DELETEs is not free
                        If Not forceFull Then FICache_ClearFolder folderKey
                        n = FI_AddFiles(fldr, ctx, folderKey)
                        FICache_SaveFolder folderKey, curPath, folderMod, n
                        mFoldersRead = mFoldersRead + 1
                    Else
                        mFoldersSkipped = mFoldersSkipped + 1
                    End If
                Else
                    FI_AddFiles fldr, ctx, ""
                    mFoldersRead = mFoldersRead + 1
                End If

                If mLimitHit Then Exit Do

                If MAX_DEPTH = 0 Or ctx.Depth < MAX_DEPTH Then
                    FI_PushSubFolders fldr, stack
                End If

                If mFolderCount Mod 20 = 0 Then
                    Application.StatusBar = "Scanning... " & Format$(mFolderCount, "#,##0") & _
                        " folders, " & Format$(mFoldersRead, "#,##0") & " read, " & _
                        Format$(mFileCount, "#,##0") & " files   (Esc to stop)"
                    DoEvents
                End If
            Else
                FI_LogSkip curPath, "Could not open - permissions, offline, or path too long"
            End If
        End If
    Loop

    GoTo Finish

ErrHandler:
    If Err.Number = 18 Then
        mCancelled = True
    Else
        errMsg = "Error " & Err.Number & ": " & Err.Description
    End If
    Err.Clear
    Resume Finish

Finish:
    On Error Resume Next

    reload = True

    If mUseCache Then
        FICache_CloseWriter

        ' Folders in the cache that we never reached this run are gone - but
        ' only trust that if the walk actually finished, otherwise a cancelled
        ' run would wipe everything it had not got to yet.
        If Not mCancelled And Len(errMsg) = 0 And Not mLimitHit Then
            For Each k In cachedFolders.Keys
                If Not seenFolders.Exists(k) Then
                    FICache_DropFolder CStr(k)
                    mFoldersDropped = mFoldersDropped + 1
                End If
            Next k
            FICache_SetMeta "Building", "0"
        End If

        mFileCount = FICache_FileCount()

        ' Nothing moved and the sheet already shows the cache? Leave it alone.
        If Not forceFull Then
            If mFoldersRead = 0 And mFoldersDropped = 0 Then
                If FI_TableRowCount(wb) = mFileCount And mFileCount > 0 Then reload = False
            End If
        End If

        If reload Then
            Set wsIndex = FI_ResetIndexSheet(wb)
            lastRow = FI_FIRST_DATA_ROW + FICache_LoadToSheet(wsIndex, FI_FIRST_DATA_ROW) - 1
        End If
        FICache_Close
    Else
        FI_Flush
        lastRow = mNextRow - 1
    End If

    elapsed = Timer - t0
    If elapsed < 0 Then elapsed = elapsed + 86400   ' ran over midnight

    If reload Then FI_FinishSheet wb, wsIndex, wsSearch, lastRow

    FI_WriteInfo wsSearch, rootPath, elapsed, reload
    FI_WriteLogSheet wb
    If reload Then FI_FreezeIndexSheet wsIndex
    FI_SetShortcuts

    skipCount = 0
    If Not mSkipped Is Nothing Then skipCount = mSkipped.Count

    Set mSheet = Nothing
    Set mSkipped = Nothing
    Erase mBuf

    Application.StatusBar = False
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Application.EnableCancelKey = prevCancel

    If quiet Then Exit Sub

    wsSearch.Activate
    wsSearch.Cells(FI_ROW_QUERY, 2).Select

    msg = Format$(mFileCount, "#,##0") & " files in the index." & vbCrLf & vbCrLf & _
          "Folders seen: " & Format$(mFolderCount, "#,##0") & vbCrLf & _
          "Folders read: " & Format$(mFoldersRead, "#,##0")
    If mUseCache Or mFoldersSkipped > 0 Then
        msg = msg & vbCrLf & "Unchanged, skipped: " & Format$(mFoldersSkipped, "#,##0")
    End If
    If mFoldersDropped > 0 Then msg = msg & vbCrLf & "Folders gone: " & Format$(mFoldersDropped, "#,##0")
    msg = msg & vbCrLf & "Took: " & Format$(elapsed, "0.0") & "s"
    msg = msg & vbCrLf & vbCrLf & "Root: " & rootPath

    If Not mUseCache Then
        msg = msg & vbCrLf & vbCrLf & "No Access cache in use - every folder was read. " & _
              "See docs/FILE_INDEX.md if you expected caching."
    End If
    If skipCount > 0 Then
        msg = msg & vbCrLf & vbCrLf & skipCount & " folder(s) could not be read - see the '" & _
              FI_SHEET_LOG & "' sheet."
    End If
    If mUseCache Then
        If FICache_WriteErrors() > 0 Then
            msg = msg & vbCrLf & vbCrLf & Format$(FICache_WriteErrors(), "#,##0") & _
                  " file(s) would not save to the cache and are missing from the index."
        End If
    End If
    If mCancelled Then msg = "Stopped early (Esc)." & vbCrLf & vbCrLf & msg
    If mLimitHit Then msg = msg & vbCrLf & vbCrLf & "Hit the Excel row limit - narrow the root folder."
    If Len(errMsg) > 0 Then msg = msg & vbCrLf & vbCrLf & errMsg
    If mFileCount = 0 Then msg = "No files found under:" & vbCrLf & rootPath & vbCrLf & vbCrLf & msg

    MsgBox msg, vbInformation, FI_TITLE
End Sub


' ============================================================================
' Walking the tree
' ============================================================================

'
' FI_AddFiles - one row per file in this folder, into whichever sink is
' active. Returns how many files it wrote.
'
Private Function FI_AddFiles(ByVal fldr As Object, ByRef ctx As TFolderCtx, _
                             ByVal folderKey As String) As Long
    Dim flist As Object
    Dim f As Object
    Dim row() As Variant
    Dim nm As String
    Dim ext As String
    Dim fullP As String
    Dim attrs As Long
    Dim sz As Variant
    Dim dm As Variant
    Dim dc As Variant
    Dim i As Long
    Dim r As Long
    Dim written As Long

    ReDim row(1 To FI_STG_COUNT)

    On Error Resume Next
    Set flist = fldr.Files
    If Err.Number <> 0 Or flist Is Nothing Then
        Err.Clear
        FI_LogSkip ctx.FullPath, "Could not list the files in this folder"
        On Error GoTo 0
        Exit Function
    End If

    For Each f In flist
        If Err.Number <> 0 Then
            Err.Clear
            Exit For
        End If

        nm = "": fullP = "": attrs = 0
        sz = Empty: dm = Empty: dc = Empty

        nm = f.Name
        fullP = f.Path
        attrs = f.Attributes
        sz = f.Size
        dm = f.DateLastModified
        dc = f.DateCreated
        If Err.Number <> 0 Then Err.Clear     ' partial info still beats none

        If Len(nm) > 0 Then
            If INCLUDE_HIDDEN Or (attrs And 6) = 0 Then
                ext = FI_ExtOf(nm)
                If Not FI_InList(SKIP_EXTENSIONS, ext) Then
                    If Not mUseCache Then
                        If mNextRow + mBufRows > FI_MAX_ROW Then
                            mLimitHit = True
                            Exit For
                        End If
                    End If

                    row(FI_STG_NAME) = nm
                    row(FI_STG_EXT) = ext
                    row(FI_STG_TYPE) = FI_TypeOf(ext)

                    If IsEmpty(sz) Then
                        row(FI_STG_SIZE) = Empty
                    Else
                        row(FI_STG_SIZE) = CDbl(sz) / 1024#
                    End If

                    If IsDate(dm) Then
                        row(FI_STG_MODIFIED) = CDate(dm)
                    Else
                        row(FI_STG_MODIFIED) = Empty
                    End If
                    If IsDate(dc) Then
                        row(FI_STG_CREATED) = CDate(dc)
                    Else
                        row(FI_STG_CREATED) = Empty
                    End If

                    row(FI_STG_DEPTH) = ctx.Depth
                    row(FI_STG_L1) = ctx.L1
                    row(FI_STG_L2) = ctx.L2
                    row(FI_STG_L3) = ctx.L3
                    row(FI_STG_L4) = ctx.L4
                    row(FI_STG_RELPATH) = ctx.RelPath
                    row(FI_STG_FULLPATH) = fullP

                    If mUseCache Then
                        FICache_AddFile folderKey, row
                    Else
                        mBufRows = mBufRows + 1
                        r = mBufRows
                        For i = 1 To FI_STG_COUNT
                            mBuf(r, i) = row(i)
                        Next i
                        If mBufRows >= BUFFER_ROWS Then FI_Flush
                    End If

                    written = written + 1
                    mFileCount = mFileCount + 1
                End If
            End If
        End If
    Next f

    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0

    FI_AddFiles = written
End Function

'
' FI_PushSubFolders - queue every readable child folder
'
Private Sub FI_PushSubFolders(ByVal fldr As Object, ByRef stack As Collection)
    Dim subs As Object
    Dim sf As Object
    Dim nm As String
    Dim p As String
    Dim attrs As Long

    On Error Resume Next
    Set subs = fldr.SubFolders
    If Err.Number <> 0 Or subs Is Nothing Then
        Err.Clear
        FI_LogSkip fldr.Path, "Could not list the subfolders"
        On Error GoTo 0
        Exit Sub
    End If

    For Each sf In subs
        If Err.Number <> 0 Then
            Err.Clear
            Exit For
        End If

        nm = "": p = "": attrs = 0
        nm = sf.Name
        p = sf.Path
        attrs = sf.Attributes
        If Err.Number <> 0 Then Err.Clear

        If Len(nm) > 0 And Len(p) > 0 Then
            If INCLUDE_HIDDEN Or (attrs And 6) = 0 Then
                If FOLLOW_JUNCTIONS Or (attrs And 1024) = 0 Then
                    If Not FI_InList(SKIP_FOLDER_NAMES, nm) Then
                        stack.Add p
                    End If
                Else
                    FI_LogSkip p, "Junction / symlink - skipped to avoid looping"
                End If
            End If
        End If
    Next sf

    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

'
' FI_TryGetFolder - bind a folder without blowing up on locked shares
'
Private Function FI_TryGetFolder(ByVal fso As Object, ByVal p As String, _
                                 ByRef outFolder As Object) As Boolean
    On Error Resume Next
    Set outFolder = fso.GetFolder(p)
    FI_TryGetFolder = (Err.Number = 0) And Not (outFolder Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function

'
' FI_FolderStamp - the folder's own last-modified time. Windows moves this
' whenever a file inside is added, removed or renamed, which is the whole
' basis of the quick refresh.
'
Private Function FI_FolderStamp(ByVal fldr As Object) As Variant
    On Error Resume Next
    FI_FolderStamp = fldr.DateLastModified
    If Err.Number <> 0 Then
        Err.Clear
        FI_FolderStamp = Empty
    End If
    On Error GoTo 0
End Function

'
' FI_SameStamp - within a couple of seconds counts as unchanged, because
' Access rounds a DATETIME to the second and NTFS does not
'
Private Function FI_SameStamp(ByVal a As Variant, ByVal b As Variant) As Boolean
    If Not IsDate(a) Then Exit Function
    If Not IsDate(b) Then Exit Function
    FI_SameStamp = (Abs(CDbl(CDate(a)) - CDbl(CDate(b))) < (2# / 86400#))
End Function

'
' FI_Flush - dump the buffer to the sheet in one shot
'
Private Sub FI_Flush()
    If mBufRows = 0 Then Exit Sub
    If mSheet Is Nothing Then Exit Sub

    mSheet.Cells(mNextRow, 1).Resize(mBufRows, FI_STG_COUNT).Value = mBuf
    mNextRow = mNextRow + mBufRows
    mBufRows = 0
End Sub

'
' FI_LogSkip - remember what we could not read
'
Private Sub FI_LogSkip(ByVal p As String, ByVal reason As String)
    If mSkipped Is Nothing Then Exit Sub
    If mSkipped.Count >= MAX_SKIP_LOG Then Exit Sub
    mSkipped.Add Array(p, reason)
End Sub


' ============================================================================
' Small helpers
' ============================================================================

'
' FI_Key - cache key for a folder. Access indexes cap out well short of a
' long UNC path, so anything oversized gets shortened and checksummed.
'
Private Function FI_Key(ByVal p As String) As String
    Dim s As String

    s = LCase$(p)
    If Len(s) <= 200 Then
        FI_Key = s
    Else
        FI_Key = Left$(s, 190) & "~" & FI_Checksum(s)
    End If
End Function

'
' FI_Checksum - djb2, kept inside 2^32 with a Double so VBA never overflows
'
Private Function FI_Checksum(ByVal s As String) As String
    Dim h As Double
    Dim hi As Double
    Dim lo As Double
    Dim i As Long

    h = 5381#
    For i = 1 To Len(s)
        h = h * 33# + AscW(Mid$(s, i, 1))
        h = h - Int(h / 4294967296#) * 4294967296#
    Next i

    hi = Int(h / 65536#)
    lo = h - hi * 65536#
    FI_Checksum = Right$("0000" & Hex$(CLng(hi)), 4) & Right$("0000" & Hex$(CLng(lo)), 4)
End Function

'
' FI_RelPath - folder path relative to the root ("" for the root itself)
'
Private Function FI_RelPath(ByVal fullFolder As String, ByVal root As String) As String
    Dim s As String

    If Len(fullFolder) <= Len(root) Then Exit Function
    s = Mid$(fullFolder, Len(root) + 1)
    If Left$(s, 1) = "\" Then s = Mid$(s, 2)
    FI_RelPath = s
End Function

'
' FI_Depth - 0 = sitting in the root folder, 1 = one folder down, etc.
'
Private Function FI_Depth(ByVal rel As String) As Long
    If Len(rel) = 0 Then Exit Function
    FI_Depth = UBound(Split(rel, "\")) + 1
End Function

'
' FI_SplitLevels - break the branch into L1..L4 for filtering
'
Private Sub FI_SplitLevels(ByRef ctx As TFolderCtx)
    Dim parts As Variant
    Dim n As Long

    ctx.L1 = "": ctx.L2 = "": ctx.L3 = "": ctx.L4 = ""
    If Len(ctx.RelPath) = 0 Then Exit Sub

    parts = Split(ctx.RelPath, "\")
    n = UBound(parts)
    If n >= 0 Then ctx.L1 = parts(0)
    If n >= 1 Then ctx.L2 = parts(1)
    If n >= 2 Then ctx.L3 = parts(2)
    If n >= 3 Then ctx.L4 = parts(3)
End Sub

'
' FI_ExtOf - lower case extension, no dot ("" for files without one)
'
Private Function FI_ExtOf(ByVal nm As String) As String
    Dim p As Long

    p = InStrRev(nm, ".")
    If p > 1 Then FI_ExtOf = LCase$(Mid$(nm, p + 1))
End Function

'
' FI_InList - is item in a "a|b|c" list (case insensitive)
'
Private Function FI_InList(ByVal listStr As String, ByVal item As String) As Boolean
    If Len(listStr) = 0 Or Len(item) = 0 Then Exit Function
    FI_InList = (InStr(1, "|" & listStr & "|", "|" & item & "|", vbTextCompare) > 0)
End Function

'
' FI_TypeOf - plain English bucket, good for slicing
'
Private Function FI_TypeOf(ByVal ext As String) As String
    Select Case ext
        Case "xls", "xlsx", "xlsm", "xlsb", "xltx", "xltm", "csv"
            FI_TypeOf = "Excel"
        Case "doc", "docx", "docm", "dot", "dotx", "rtf"
            FI_TypeOf = "Word"
        Case "ppt", "pptx", "pptm", "pot", "potx"
            FI_TypeOf = "PowerPoint"
        Case "pdf"
            FI_TypeOf = "PDF"
        Case "msg", "eml", "pst", "ost"
            FI_TypeOf = "Email"
        Case "jpg", "jpeg", "png", "gif", "bmp", "tif", "tiff", "heic", "svg", "webp", "ico"
            FI_TypeOf = "Image"
        Case "mp4", "mov", "avi", "mkv", "wmv", "m4v", "mpg", "mpeg"
            FI_TypeOf = "Video"
        Case "mp3", "wav", "m4a", "wma", "aac", "flac"
            FI_TypeOf = "Audio"
        Case "zip", "7z", "rar", "tar", "gz", "cab"
            FI_TypeOf = "Archive"
        Case "txt", "md", "log", "ini", "cfg", "yaml", "yml"
            FI_TypeOf = "Text"
        Case "bas", "cls", "frm", "vb", "vbs", "py", "js", "ts", "sql", "json", "xml", _
             "html", "htm", "css", "java", "cs", "cpp", "c", "h", "ps1", "bat", "sh", "r"
            FI_TypeOf = "Code"
        Case "mdb", "accdb", "db", "sqlite", "parquet", "dbf"
            FI_TypeOf = "Database"
        Case "dwg", "dxf", "rvt", "skp"
            FI_TypeOf = "CAD"
        Case "exe", "dll", "sys", "msi"
            FI_TypeOf = "Program"
        Case ""
            FI_TypeOf = "No extension"
        Case Else
            FI_TypeOf = "Other"
    End Select
End Function

'
' FI_AgeBucket - numbered so slicers and sorts keep the sensible order
'
Private Function FI_AgeBucket(ByVal d As Date) As String
    Dim days As Double

    days = mToday - CDbl(d)
    Select Case days
        Case Is < 1#:     FI_AgeBucket = "1. Today"
        Case Is <= 7#:    FI_AgeBucket = "2. Last 7 days"
        Case Is <= 30#:   FI_AgeBucket = "3. Last 30 days"
        Case Is <= 90#:   FI_AgeBucket = "4. Last 3 months"
        Case Is <= 365#:  FI_AgeBucket = "5. Last 12 months"
        Case Is <= 1095#: FI_AgeBucket = "6. 1-3 years"
        Case Else:        FI_AgeBucket = "7. Over 3 years"
    End Select
End Function

'
' FI_PickFolder - folder browser, "" if the user backs out
'
Private Function FI_PickFolder() As String
    Dim fd As FileDialog

    On Error Resume Next
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    On Error GoTo 0
    If fd Is Nothing Then
        FI_PickFolder = Trim$(InputBox("Full path of the folder to index:", FI_TITLE))
        Exit Function
    End If

    With fd
        .Title = "Pick the root folder to index"
        .AllowMultiSelect = False
        If .Show = -1 Then FI_PickFolder = .SelectedItems(1)
    End With
End Function

'
' FI_GetSheet - sheet by name, Nothing if it is not there
'
Private Function FI_GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set FI_GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function

'
' FI_ColLetter - 3 -> "C"
'
Private Function FI_ColLetter(ByVal ws As Worksheet, ByVal c As Long) As String
    FI_ColLetter = Split(ws.Cells(1, c).Address(True, False), "$")(0)
End Function

'
' FI_TableRowCount - how many rows the sheet is showing right now
'
Private Function FI_TableRowCount(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim lo As ListObject

    On Error Resume Next
    Set ws = wb.Worksheets(FI_SHEET_INDEX)
    If ws Is Nothing Then Exit Function
    Set lo = ws.ListObjects(FI_TABLE)
    If lo Is Nothing Then Exit Function
    If Not lo.DataBodyRange Is Nothing Then FI_TableRowCount = lo.DataBodyRange.Rows.Count
    Err.Clear
    On Error GoTo 0
End Function


' ============================================================================
' The index sheet
' ============================================================================

'
' FI_ResetIndexSheet - wipe (or create) the sheet ready for the staging block
'
Private Function FI_ResetIndexSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    Dim textCols As Variant
    Dim i As Long

    Set ws = FI_GetSheet(wb, FI_SHEET_INDEX)
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        On Error Resume Next
        ws.Name = FI_SHEET_INDEX
        On Error GoTo 0
    End If

    FI_DeleteSlicers wb
    Do While ws.ListObjects.Count > 0
        ws.ListObjects(1).Delete
    Loop
    ws.Hyperlinks.Delete
    ws.Cells.Clear
    ws.Cells.NumberFormat = "General"

    ' Text format up front, so a file called "=rates.xlsx" stays a name and
    ' not a broken formula. These are staging positions - the two link
    ' columns get inserted afterwards and everything shifts right.
    textCols = Array(FI_STG_NAME, FI_STG_EXT, FI_STG_TYPE, FI_STG_L1, FI_STG_L2, _
                     FI_STG_L3, FI_STG_L4, FI_STG_RELPATH, FI_STG_FULLPATH)
    For i = LBound(textCols) To UBound(textCols)
        ws.Columns(textCols(i)).NumberFormat = "@"
    Next i

    Set FI_ResetIndexSheet = ws
End Function

'
' FI_FinishSheet - staging block in, finished table out
'
Private Sub FI_FinishSheet(ByVal wb As Workbook, ByVal ws As Worksheet, _
                           ByVal wsSearch As Worksheet, ByVal lastRow As Long)
    Dim lo As ListObject
    Dim hdr As Variant
    Dim widths As Variant
    Dim i As Long
    Dim n As Long

    If ws Is Nothing Then Exit Sub
    n = lastRow - FI_FIRST_DATA_ROW + 1
    If n < 0 Then n = 0

    ' make room for the two link columns
    ws.Range("B:C").Insert Shift:=xlToRight
    ws.Columns(FI_COL_OPENFILE).NumberFormat = "General"
    ws.Columns(FI_COL_OPENFOLDER).NumberFormat = "General"
    ws.Columns(FI_COL_AGE).NumberFormat = "@"
    ws.Columns(FI_COL_HIT).NumberFormat = "General"

    hdr = Array("File Name", "Open File", "Open Folder", "Ext", "Type", "Size (KB)", _
                "Date Modified", "Date Created", "Depth", "L1", "L2", "L3", "L4", _
                "Folder Path", FI_HDR_FULLPATH, "Modified Year", "Age", FI_HDR_HIT)
    ws.Range(ws.Cells(FI_HEADER_ROW, 1), ws.Cells(FI_HEADER_ROW, FI_COL_COUNT)).Value = hdr

    widths = Array(46, 9, 11, 7, 12, 11, 17, 17, 7, 20, 20, 20, 20, 42, 62, 8, 15, 6)
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i

    If n > 0 Then
        ws.Cells(FI_FIRST_DATA_ROW, FI_COL_SIZE).Resize(n, 1).NumberFormat = "#,##0.0"
        ws.Cells(FI_FIRST_DATA_ROW, FI_COL_MODIFIED).Resize(n, 1).NumberFormat = "yyyy-mm-dd hh:mm"
        ws.Cells(FI_FIRST_DATA_ROW, FI_COL_CREATED).Resize(n, 1).NumberFormat = "yyyy-mm-dd hh:mm"
        ws.Cells(FI_FIRST_DATA_ROW, FI_COL_DEPTH).Resize(n, 1).NumberFormat = "0"
        ws.Cells(FI_FIRST_DATA_ROW, FI_COL_YEAR).Resize(n, 1).NumberFormat = "0"
        ws.Cells(FI_FIRST_DATA_ROW, FI_COL_OPENFILE).Resize(n, 2).HorizontalAlignment = xlCenter
    End If

    With ws.Range("A1")
        .Value = "FILE INDEX"
        .Font.Bold = True
        .Font.Size = 14
    End With
    ws.Range("A2").Value = Format$(n, "#,##0") & " files indexed"
    ws.Range("A2").Font.Italic = True
    ws.Range("A2").Font.Color = RGB(90, 90, 90)

    ws.Hyperlinks.Add Anchor:=ws.Cells(1, FI_COL_EXT), Address:="", _
                      SubAddress:="'" & FI_SHEET_SEARCH & "'!A1", _
                      TextToDisplay:="<< Back to Search"

    If n = 0 Then Exit Sub      ' headers only - nothing to make a table out of

    On Error Resume Next
    Set lo = ws.ListObjects.Add(xlSrcRange, _
             ws.Range(ws.Cells(FI_HEADER_ROW, 1), ws.Cells(lastRow, FI_COL_COUNT)), , xlYes)
    On Error GoTo 0
    If lo Is Nothing Then Exit Sub

    On Error Resume Next
    lo.Name = FI_TABLE
    lo.TableStyle = "TableStyleMedium2"
    Err.Clear
    On Error GoTo 0

    FI_SetColumnFormula lo, "Open File", FI_FmlOpenFile(), FI_FmlOpenFileA1(ws)
    FI_SetColumnFormula lo, "Open Folder", FI_FmlOpenFolder(), FI_FmlOpenFolderA1(ws)
    FI_SetColumnFormula lo, "Modified Year", FI_FmlYear(), FI_FmlYearA1(ws)
    FI_SetColumnFormula lo, FI_HDR_HIT, FI_FmlHit(), FI_FmlHitA1(ws)

    FI_FillAge ws, FI_FIRST_DATA_ROW, lastRow

    ' group by folder so the table reads like the tree
    On Error Resume Next
    If n <= 200000 Then
        With lo.Sort
            .SortFields.Clear
            .SortFields.Add Key:=lo.ListColumns("Folder Path").DataBodyRange, _
                            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add Key:=lo.ListColumns("File Name").DataBodyRange, _
                            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .Header = xlYes
            .Apply
        End With
        Err.Clear
    End If
    On Error GoTo 0

    FI_AddSlicers wb, lo, wsSearch
End Sub

'
' FI_SetColumnFormula - structured references first, plain A1 as a fallback
' for older Excel builds that choke on them
'
Private Sub FI_SetColumnFormula(ByVal lo As ListObject, ByVal headerName As String, _
                                ByVal structured As String, ByVal a1 As String)
    On Error Resume Next
    lo.ListColumns(headerName).DataBodyRange.Formula = structured
    If Err.Number <> 0 Then
        Err.Clear
        lo.ListColumns(headerName).DataBodyRange.Formula = a1
        Err.Clear
    End If
    On Error GoTo 0
End Sub

' "#" has to be swapped out or Excel reads the rest of the path as a bookmark
Private Function FI_FmlOpenFile() As String
    FI_FmlOpenFile = "=IF([@[Full Path]]="""","""",HYPERLINK(SUBSTITUTE([@[Full Path]],""#"",""%23""),""Open""))"
End Function

Private Function FI_FmlOpenFolder() As String
    FI_FmlOpenFolder = "=IF([@[Full Path]]="""","""",HYPERLINK(SUBSTITUTE(LEFT([@[Full Path]]," & _
                       "LEN([@[Full Path]])-LEN([@[File Name]])-1),""#"",""%23""),""Folder""))"
End Function

Private Function FI_FmlYear() As String
    FI_FmlYear = "=IF([@[Date Modified]]="""","""",YEAR([@[Date Modified]]))"
End Function

Private Function FI_FmlHit() As String
    FI_FmlHit = "=FileIndexHit([@[File Name]],[@[Folder Path]],[@[Date Modified]]," & _
                "[@Ext],[@[Size (KB)]],fiQuery,fiFolder,fiExt,fiFrom,fiTo,fiMinKB)"
End Function

Private Function FI_FmlOpenFileA1(ByVal ws As Worksheet) As String
    Dim p As String

    p = FI_ColLetter(ws, FI_COL_FULLPATH) & CStr(FI_FIRST_DATA_ROW)
    FI_FmlOpenFileA1 = "=IF(" & p & "="""","""",HYPERLINK(SUBSTITUTE(" & p & _
                       ",""#"",""%23""),""Open""))"
End Function

Private Function FI_FmlOpenFolderA1(ByVal ws As Worksheet) As String
    Dim p As String
    Dim nm As String

    p = FI_ColLetter(ws, FI_COL_FULLPATH) & CStr(FI_FIRST_DATA_ROW)
    nm = FI_ColLetter(ws, FI_COL_NAME) & CStr(FI_FIRST_DATA_ROW)
    FI_FmlOpenFolderA1 = "=IF(" & p & "="""","""",HYPERLINK(SUBSTITUTE(LEFT(" & p & _
                         ",LEN(" & p & ")-LEN(" & nm & ")-1),""#"",""%23""),""Folder""))"
End Function

Private Function FI_FmlYearA1(ByVal ws As Worksheet) As String
    Dim d As String

    d = FI_ColLetter(ws, FI_COL_MODIFIED) & CStr(FI_FIRST_DATA_ROW)
    FI_FmlYearA1 = "=IF(" & d & "="""","""",YEAR(" & d & "))"
End Function

Private Function FI_FmlHitA1(ByVal ws As Worksheet) As String
    Dim r As String

    r = CStr(FI_FIRST_DATA_ROW)
    FI_FmlHitA1 = "=FileIndexHit(" & _
        FI_ColLetter(ws, FI_COL_NAME) & r & "," & _
        FI_ColLetter(ws, FI_COL_RELPATH) & r & "," & _
        FI_ColLetter(ws, FI_COL_MODIFIED) & r & "," & _
        FI_ColLetter(ws, FI_COL_EXT) & r & "," & _
        FI_ColLetter(ws, FI_COL_SIZE) & r & "," & _
        "fiQuery,fiFolder,fiExt,fiFrom,fiTo,fiMinKB)"
End Function

'
' FI_FillAge - buckets as values, not formulas. A formula would need TODAY(),
' which is volatile and would recalculate the whole column constantly.
'
Private Sub FI_FillAge(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long)
    Dim vals As Variant
    Dim out() As Variant
    Dim n As Long
    Dim i As Long

    n = lastRow - firstRow + 1
    If n < 1 Then Exit Sub

    On Error Resume Next
    If n = 1 Then
        vals = ws.Cells(firstRow, FI_COL_MODIFIED).Value2
        If IsNumeric(vals) Then
            If vals > 0 Then ws.Cells(firstRow, FI_COL_AGE).Value = FI_AgeBucket(CDate(vals))
        End If
        On Error GoTo 0
        Exit Sub
    End If

    vals = ws.Cells(firstRow, FI_COL_MODIFIED).Resize(n, 1).Value2
    ReDim out(1 To n, 1 To 1)
    For i = 1 To n
        out(i, 1) = ""
        If IsNumeric(vals(i, 1)) Then
            If vals(i, 1) > 0 Then out(i, 1) = FI_AgeBucket(CDate(vals(i, 1)))
        End If
    Next i
    ws.Cells(firstRow, FI_COL_AGE).Resize(n, 1).Value = out
    Err.Clear
    On Error GoTo 0
End Sub

'
' FI_FreezeIndexSheet - keep the title and headers on screen
'
Private Sub FI_FreezeIndexSheet(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(FI_FIRST_DATA_ROW, 1).Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub


' ============================================================================
' Slicers - click-to-filter tiles on the Search sheet
' ============================================================================

' Everything here is late bound on purpose - slicers only exist in Excel 2010
' and later, and Add2 only in 2013 and later. Late binding means an older
' Excel skips the slicers instead of refusing to compile the whole module.
Private Function FI_SlicerCaches(ByVal wb As Workbook) As Object
    On Error Resume Next
    Set FI_SlicerCaches = CallByName(wb, "SlicerCaches", VbGet)
    On Error GoTo 0
End Function

Private Sub FI_DeleteSlicers(ByVal wb As Workbook)
    Dim caches As Object
    Dim i As Long

    Set caches = FI_SlicerCaches(wb)
    If caches Is Nothing Then Exit Sub

    On Error Resume Next
    For i = caches.Count To 1 Step -1
        If Left$(caches(i).Name, 8) = "fiSlicer" Then caches(i).Delete
        Err.Clear
    Next i
    On Error GoTo 0
End Sub

Private Sub FI_AddSlicers(ByVal wb As Workbook, ByVal lo As ListObject, ByVal ws As Worksheet)
    Dim baseLeft As Single
    Dim baseTop As Single

    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    baseLeft = ws.Range("F3").Left
    baseTop = ws.Range("F3").Top

    FI_AddOneSlicer wb, lo, ws, "Type", "fiSlicerType", baseTop, baseLeft
    FI_AddOneSlicer wb, lo, ws, "Age", "fiSlicerAge", baseTop, baseLeft + 160
    FI_AddOneSlicer wb, lo, ws, "L1", "fiSlicerL1", baseTop, baseLeft + 320
    FI_AddOneSlicer wb, lo, ws, "L2", "fiSlicerL2", baseTop, baseLeft + 480
    On Error GoTo 0
End Sub

Private Sub FI_AddOneSlicer(ByVal wb As Workbook, ByVal lo As ListObject, _
                            ByVal ws As Worksheet, ByVal fieldName As String, _
                            ByVal cacheName As String, ByVal topPos As Single, _
                            ByVal leftPos As Single)
    Dim caches As Object
    Dim sc As Object

    Set caches = FI_SlicerCaches(wb)
    If caches Is Nothing Then Exit Sub

    On Error Resume Next
    Set sc = caches.Add2(lo, fieldName, cacheName)
    If sc Is Nothing Then
        Err.Clear
        Exit Sub
    End If
    sc.Slicers.Add SlicerDestination:=ws, Caption:=fieldName, _
                   Top:=topPos, Left:=leftPos, Width:=150, Height:=200
    Err.Clear
    On Error GoTo 0
End Sub


' ============================================================================
' The Search sheet
' ============================================================================

'
' FI_EnsureSearchSheet - build it if missing, always redo the furniture,
' never clobber whatever the user has already typed in the boxes
'
Private Function FI_EnsureSearchSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    Dim isNew As Boolean

    Set ws = FI_GetSheet(wb, FI_SHEET_SEARCH)
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        On Error Resume Next
        ws.Name = FI_SHEET_SEARCH
        On Error GoTo 0
        isNew = True
    End If

    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 52
    ws.Columns("C").ColumnWidth = 3
    ws.Columns("D").ColumnWidth = 18
    ws.Columns("E").ColumnWidth = 3

    With ws.Range("A1")
        .Value = "FILE INDEX - SEARCH"
        .Font.Bold = True
        .Font.Size = 16
    End With
    ws.Range("A2").Value = "Type what you are after, then click Search (or press Ctrl+Shift+F)."

    FI_Label ws, 4, "WHAT ARE YOU LOOKING FOR?"
    FI_Criterion ws, FI_ROW_QUERY, "Words in name or path", _
        "All words must appear. ""quoted phrase"" for exact, -word to exclude, * as a wildcard."
    FI_Criterion ws, FI_ROW_FOLDER, "Folder branch contains", _
        "Narrows to a branch, e.g. Fund VII  or  Legal\Contracts"
    FI_Criterion ws, FI_ROW_EXT, "File type / extension", _
        "e.g. pdf, xlsx, docx  -  or xls* for all Excel. Blank = every type."
    FI_Criterion ws, FI_ROW_FROM, "Modified on or after", _
        "A date. Leave blank for no lower bound."
    FI_Criterion ws, FI_ROW_TO, "Modified on or before", _
        "A date. The whole of that day counts as a match."
    FI_Criterion ws, FI_ROW_MINKB, "Minimum size (KB)", _
        "Blank or 0 shows every size."

    ws.Cells(FI_ROW_FROM, 2).NumberFormat = "yyyy-mm-dd"
    ws.Cells(FI_ROW_TO, 2).NumberFormat = "yyyy-mm-dd"
    ws.Cells(FI_ROW_MINKB, 2).NumberFormat = "#,##0"

    FI_Label ws, 17, "THIS INDEX"
    FI_Criterion ws, FI_ROW_ROOT, "Folder to index", _
        "Type or paste a path here, or use the Change folder button. " & _
        "Ignored if ROOT_FOLDER is set in the code."
    ws.Cells(FI_ROW_ROOT, 2).NumberFormat = "@"

    ws.Cells(FI_ROW_FILES, 1).Value = "Files indexed"
    ws.Cells(FI_ROW_BUILT, 1).Value = "Index updated"
    ws.Cells(FI_ROW_HITS, 1).Value = "Matches showing"
    ws.Cells(FI_ROW_CACHE, 1).Value = "Cache file"
    ws.Cells(FI_ROW_LASTRUN, 1).Value = "Last scan"
    ws.Range(ws.Cells(FI_ROW_FILES, 1), ws.Cells(FI_ROW_LASTRUN, 1)).Font.Bold = True
    ws.Cells(FI_ROW_BUILT, 2).NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Range(ws.Cells(FI_ROW_FILES, 2), ws.Cells(FI_ROW_LASTRUN, 2)).Font.Color = RGB(90, 90, 90)

    If isNew Then
        ws.Range(ws.Cells(FI_ROW_QUERY, 2), ws.Cells(FI_ROW_MINKB, 2)).ClearContents
    End If
    If Len(Trim$(ROOT_FOLDER)) > 0 Then ws.Cells(FI_ROW_ROOT, 2).Value = Trim$(ROOT_FOLDER)

    FI_AddButtons ws
    Set FI_EnsureSearchSheet = ws
End Function

'
' FI_Label - a section heading
'
Private Sub FI_Label(ByVal ws As Worksheet, ByVal r As Long, ByVal caption As String)
    With ws.Cells(r, 1)
        .Value = caption
        .Font.Bold = True
        .Font.Color = RGB(60, 90, 150)
    End With
End Sub

'
' FI_Criterion - label, input box, and the hint underneath it
'
Private Sub FI_Criterion(ByVal ws As Worksheet, ByVal r As Long, _
                         ByVal caption As String, ByVal hint As String)
    ws.Cells(r, 1).Value = caption
    ws.Cells(r, 1).Font.Bold = True

    With ws.Cells(r, 2)
        .Interior.Color = RGB(255, 252, 219)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(190, 190, 190)
        .HorizontalAlignment = xlLeft
    End With

    With ws.Cells(r + 1, 1)
        .Value = hint
        .Font.Italic = True
        .Font.Size = 8
        .Font.Color = RGB(120, 120, 120)
    End With
End Sub

'
' FI_AddButtons - the controls down the side
'
Private Sub FI_AddButtons(ByVal ws As Worksheet)
    FI_AddOneButton ws, "fiBtnSearch", "Search", "SearchFileIndex", ws.Cells(FI_ROW_QUERY, 4)
    FI_AddOneButton ws, "fiBtnClear", "Clear search", "ClearFileIndexSearch", ws.Cells(FI_ROW_FOLDER, 4)
    FI_AddOneButton ws, "fiBtnRefresh", "Refresh (changes only)", "RefreshFileIndex", ws.Cells(FI_ROW_EXT, 4)
    FI_AddOneButton ws, "fiBtnRebuild", "Full rebuild", "RebuildFileIndexFull", ws.Cells(FI_ROW_FROM, 4)
    FI_AddOneButton ws, "fiBtnFolder", "Change folder...", "ChooseIndexFolder", ws.Cells(FI_ROW_TO, 4)
End Sub

Private Sub FI_AddOneButton(ByVal ws As Worksheet, ByVal shapeName As String, _
                            ByVal caption As String, ByVal macroName As String, _
                            ByVal anchor As Range)
    Dim shp As Shape

    On Error Resume Next
    ws.Shapes(shapeName).Delete
    Err.Clear

    Set shp = ws.Shapes.AddFormControl(xlButtonControl, anchor.Left, anchor.Top, 120, 22)
    If shp Is Nothing Then
        Err.Clear
        Exit Sub
    End If
    shp.Name = shapeName
    shp.OnAction = macroName
    shp.TextFrame.Characters.Text = caption
    Err.Clear
    On Error GoTo 0
End Sub

'
' FI_DefineNames - the criteria cells the Hit formula points at
'
Private Sub FI_DefineNames(ByVal wb As Workbook, ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    FI_SetName wb, "fiQuery", ws.Cells(FI_ROW_QUERY, 2)
    FI_SetName wb, "fiFolder", ws.Cells(FI_ROW_FOLDER, 2)
    FI_SetName wb, "fiExt", ws.Cells(FI_ROW_EXT, 2)
    FI_SetName wb, "fiFrom", ws.Cells(FI_ROW_FROM, 2)
    FI_SetName wb, "fiTo", ws.Cells(FI_ROW_TO, 2)
    FI_SetName wb, "fiMinKB", ws.Cells(FI_ROW_MINKB, 2)
End Sub

Private Sub FI_SetName(ByVal wb As Workbook, ByVal nm As String, ByVal rng As Range)
    On Error Resume Next
    wb.Names(nm).Delete
    Err.Clear
    wb.Names.Add Name:=nm, RefersTo:=rng
    Err.Clear
    On Error GoTo 0
End Sub

'
' FI_WriteInfo - stamp the run details on the Search sheet
'
Private Sub FI_WriteInfo(ByVal ws As Worksheet, ByVal rootPath As String, _
                         ByVal elapsed As Double, ByVal reloaded As Boolean)
    Dim s As String

    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    ws.Cells(FI_ROW_ROOT, 2).Value = rootPath
    ws.Cells(FI_ROW_FILES, 2).Value = Format$(mFileCount, "#,##0") & " files"
    If reloaded Then ws.Cells(FI_ROW_BUILT, 2).Value = Now

    If mUseCache Then
        ws.Cells(FI_ROW_CACHE, 2).Value = FICache_Path()
    Else
        ws.Cells(FI_ROW_CACHE, 2).Value = "not in use - every folder read each time"
    End If

    s = Format$(Now, "yyyy-mm-dd hh:mm") & " - " & _
        Format$(mFolderCount, "#,##0") & " folders seen, " & _
        Format$(mFoldersRead, "#,##0") & " read"
    If mFoldersSkipped > 0 Then s = s & ", " & Format$(mFoldersSkipped, "#,##0") & " unchanged"
    If mFoldersDropped > 0 Then s = s & ", " & Format$(mFoldersDropped, "#,##0") & " gone"
    s = s & ", " & Format$(elapsed, "0.0") & "s"
    If mCancelled Then s = s & " (stopped early)"
    If Not reloaded Then s = s & " - no changes, sheet left as it was"
    ws.Cells(FI_ROW_LASTRUN, 2).Value = s

    Err.Clear
    On Error GoTo 0
End Sub

'
' FI_WriteLogSheet - what we could not read, so nobody assumes the index
' is complete when it is not
'
Private Sub FI_WriteLogSheet(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim i As Long
    Dim item As Variant

    On Error Resume Next
    Set ws = FI_GetSheet(wb, FI_SHEET_LOG)

    If mSkipped Is Nothing Then Exit Sub
    If mSkipped.Count = 0 Then
        If Not ws Is Nothing Then ws.Delete
        Exit Sub
    End If

    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = FI_SHEET_LOG
    End If
    ws.Cells.Clear

    ws.Range("A1").Value = "Folders that could not be read"
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "These are NOT in the index. Usually permissions, offline " & _
                           "cloud files, or paths over 260 characters."
    ws.Range("A4").Value = "Folder"
    ws.Range("B4").Value = "Reason"
    ws.Range("A4:B4").Font.Bold = True
    ws.Columns("A").ColumnWidth = 80
    ws.Columns("B").ColumnWidth = 55

    For i = 1 To mSkipped.Count
        item = mSkipped(i)
        ws.Cells(4 + i, 1).Value = item(0)
        ws.Cells(4 + i, 2).Value = item(1)
    Next i
    On Error GoTo 0
End Sub

'
' FI_SetShortcuts - Ctrl+Shift+F searches, Ctrl+Shift+D clears
'
Private Sub FI_SetShortcuts()
    On Error Resume Next
    Application.MacroOptions Macro:="SearchFileIndex", ShortcutKey:="F"
    Application.MacroOptions Macro:="ClearFileIndexSearch", ShortcutKey:="D"
    Err.Clear
    On Error GoTo 0
End Sub
