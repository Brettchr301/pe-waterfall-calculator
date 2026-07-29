# File Index - "Google" for a folder tree

Three VBA modules that crawl a root folder and everything underneath it, then
drop the result into a searchable Excel table: one row per file, a link that
opens the document, a link that opens the folder it lives in, the dates, and
the folder branch broken into levels so you can filter to a branch.

The index is cached in an Access database, so after the first build a refresh
only reads the folders that have actually changed.

- `src/FileIndexBuilder.bas` - the crawler and the sheet builder
- `src/FileIndexSearch.bas` - the search function and the buttons
- `src/FileIndexCache.bas` - the Access cache

Windows Excel only. It uses `Scripting.FileSystemObject`, which does not
exist in Excel for Mac.

## Install (2 minutes)

1. Open a new workbook and save it as **Excel Macro-Enabled Workbook
   (`.xlsm`)**. A normal `.xlsx` throws the code away when you close it.
2. `Alt` + `F11` to open the VBA editor.
3. `File > Import File...` and import **all three** `.bas` files. They call
   each other, so you need the set.
   (No file to import? Insert three modules and paste the contents in - just
   drop the first `Attribute VB_Name = ...` line, the editor adds that.)
4. Open `FileIndexBuilder` and put your folder in `ROOT_FOLDER` at the top:

   ```vba
   Private Const ROOT_FOLDER As String = "\\fileserver\Deals"
   ```

   Leave it blank if you would rather type the path on the Search sheet, or
   be prompted with a folder browser the first time.
5. `Alt` + `F11` back to Excel, `Alt` + `F8`, run **BuildFileIndex**.

Everything else - the sheets, the table, the buttons, the slicers, the cache
file - gets built for you.

## Telling it where to look

Three ways, in order of precedence:

| Where | When to use it |
|---|---|
| `ROOT_FOLDER` in the code | You always index the same place. Nothing can accidentally change it. |
| **Folder to index** on the Search sheet | You want to retarget it without opening the VBA editor. Only used when `ROOT_FOLDER` is blank. |
| The **Change folder...** button | Same thing with a folder browser. Also only when `ROOT_FOLDER` is blank. |

Point it somewhere new and the cache is thrown away and rebuilt, because the
cached rows belong to the old root.

## The cache

The first build reads every folder and writes the lot to
`FileIndexCache.accdb`, which lands next to the workbook unless you set
`CACHE_PATH`. That first run is the slow one.

Every run after that is a **refresh**: it walks the folder tree, compares
each folder's own timestamp against the one in the cache, and only opens the
folders where the two differ. Windows moves a folder's timestamp whenever a
file inside it is added, deleted or renamed, so an unchanged timestamp means
an unchanged folder listing. Folders in the cache that no longer exist are
dropped at the end.

In practice a tree that took four minutes to build cold refreshes in a few
seconds, because the expensive part - opening every folder and reading the
size and dates of every file in it - is skipped for the 99% of folders where
nothing happened.

### The one thing it will miss

A folder's timestamp moves when a file is **added, deleted or renamed**. It
does *not* move when an existing file is edited **in place**, keeping the
same name. For those files the row stays in the index but its **Date
Modified** can be stale until a full rebuild.

How much this matters depends on the app. Word, Excel and PowerPoint save by
writing a temporary file and renaming it over the original, which *does* move
the folder timestamp, so Office documents are caught. Apps that write
straight into the existing file - many text editors, some line-of-business
systems, files appended to by a script - are not.

If that matters to you, either run **Full rebuild** on a schedule (say
overnight, or Monday morning), or set `DEEP_VERIFY = True` to re-read every
folder every time, which keeps the cache but gives up the speed.

### What you need for it to work

The Access database engine, i.e. one of:

- Microsoft Access installed, or
- the free **Microsoft Access Database Engine** redistributable.

It has to match your Excel's **bitness** - 64-bit Excel needs the 64-bit
engine. If neither is there, nothing breaks: the macro says so and falls back
to reading the whole tree into the sheet every time, exactly as it did before
the cache existed. You can also force that with `USE_CACHE = False`.

The cache is a normal `.accdb` - open it in Access and query it if you want.
Point `CACHE_PATH` at a share and several people can read one cache, but only
one person at a time should refresh it.

## What you end up with

**Search** sheet - the front door:

| Box | What it does |
|---|---|
| Words in name or path | The main search. Multiple words all have to match. |
| Folder branch contains | Narrows to a branch, e.g. `Fund VII` or `Legal\Contracts`. |
| File type / extension | `pdf`, or `pdf, xlsx, docx`, or `xls*` for anything Excel. |
| Modified on or after | Date. The whole of that day counts. |
| Modified on or before | Date. Same. |
| Minimum size (KB) | Blank or 0 means any size. |
| Folder to index | The root, when `ROOT_FOLDER` is blank. |

Buttons for **Search**, **Clear search**, **Refresh (changes only)**, **Full
rebuild** and **Change folder...**, plus click-to-filter slicers for Type,
Age, L1 and L2, and a note of when the index was last updated and what the
last scan did. `Ctrl` + `Shift` + `F` searches, `Ctrl` + `Shift` + `D`
clears.

**File Index** sheet - the results table (`tblFiles`):

| Column | Notes |
|---|---|
| File Name | |
| Open File | Click to open the document in whatever owns that file type. |
| Open Folder | Click to open the containing folder in Explorer. |
| Ext, Type | `xlsx` / `Excel`, `pdf` / `PDF`, and so on. |
| Size (KB) | |
| Date Modified, Date Created | |
| Depth | 0 = sitting in the root folder. |
| L1 - L4 | The folder branch, one column per level. This is how you filter by branch. |
| Folder Path | Path relative to the root. |
| Full Path | The whole thing, for copying. |
| Modified Year | Handy for filtering a year in one click. |
| Age | `1. Today`, `2. Last 7 days` ... `7. Over 3 years`, recalculated every time the sheet is reloaded. |
| Hit | `Yes` when the row matches the Search sheet. This is what the Search button filters on. |

Every column has a normal Excel filter dropdown too, so you can slice by
hand without touching the Search sheet - including Excel's own date filters
(This Month, Last Quarter, Between...) on the two date columns.

## Search syntax

The main box takes more than one word:

| You type | You get |
|---|---|
| `invoice 2024` | Both words, anywhere in the name or the path |
| `"final draft"` | That exact phrase |
| `report -draft` | Has `report`, does not have `draft` |
| `budget*q3` | `*` and `?` are wildcards |
| `fund vii "side letter" -old` | All of it at once |

Case does not matter. Every box you fill in narrows the result further, so
`invoice` + branch `Fund VII` + type `pdf` + modified after `2024-01-01` is
four filters stacked.

Hitting **Search** refreshes the index first, so you are always searching
current data. If your tree is big or on the far end of a VPN and you would
rather that did not happen on every search, set:

```vba
Public Const FI_REFRESH_ON_SEARCH As Boolean = False
```

and use the Refresh button when you want it. When a refresh finds nothing
changed it leaves the sheet completely alone - no rebuild, no flicker.

## The macros

| Macro | What it does |
|---|---|
| `BuildFileIndex` | Build it, or bring it up to date if a cache is already there. |
| `RefreshFileIndex` | Changed folders only. The quick one. |
| `RebuildFileIndexFull` | Ignore the cache and read every folder again. |
| `ChooseIndexFolder` | Point it at a different root. |
| `SearchFileIndex` | Apply the Search sheet to the table. |
| `ClearFileIndexSearch` | Empty the boxes, show everything. |
| `OpenSelectedFile` | Open the file on the current row. |
| `RevealSelectedFile` | Open Explorer with that file highlighted. |
| `CompactFileIndexCache` | Shrink the `.accdb` after a lot of churn. |

## Settings

Top of `FileIndexBuilder.bas`, then rebuild:

```vba
Private Const ROOT_FOLDER As String = ""            ' the folder to index
Private Const CACHE_PATH As String = ""             ' blank = beside the workbook
Private Const USE_CACHE As Boolean = True           ' False = always full crawl
Private Const DEEP_VERIFY As Boolean = False        ' True = re-read every folder
Private Const MAX_DEPTH As Long = 0                 ' 0 = go all the way down
Private Const INCLUDE_HIDDEN As Boolean = False     ' hidden / system files
Private Const FOLLOW_JUNCTIONS As Boolean = False   ' reparse points - can loop
Private Const SKIP_FOLDER_NAMES As String = "$RECYCLE.BIN|System Volume Information|node_modules|.git|.svn|__pycache__"
Private Const SKIP_EXTENSIONS As String = "tmp"
Public Const FI_REFRESH_ON_SEARCH As Boolean = True ' refresh when you hit Search
```

## Optional: search as you type

The Search button exists because a live search on a big index is slow. If
your index is small (say under 20,000 files) and you want it live, right
click the **Search** sheet tab, `View Code`, and paste:

```vba
Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Me.Range("B5,B7,B9,B11,B13,B15")) Is Nothing Then
        SearchFileIndex
    End If
End Sub
```

## Things worth knowing

- **Big trees take a while the first time.** Roughly 20-60k files a minute
  over a local disk, a lot slower over VPN. The status bar counts up as it
  goes, and `Esc` stops it early and keeps whatever it had found. A cancelled
  run leaves the cache consistent - it just does not delete anything it never
  got to, and the next run picks up where it makes sense to.
- **Folders it could not read** land on an `Index Log` sheet - permissions,
  offline files, or paths over the Windows 260 character limit. Those files
  are *not* in the index, so check that sheet before treating the index as
  complete.
- **OneDrive / SharePoint.** Online-only files are indexed from their local
  placeholder, so name and dates are right, but crawling a synced library
  can be slow and clicking a link may trigger a download.
- **Junctions and symlinks are skipped** by default, because a junction that
  points at its own parent makes the crawl run forever. There is also a
  visited-folder guard as a second line of defence.
- **Excel's limit is 1,048,576 rows.** If you hit it the macro stops and
  tells you; index a narrower root.
- **Links break if the files move.** They are plain paths, not tracked
  references.
- **The `.accdb` bloats** as rows come and go, the way Access files do. Run
  `CompactFileIndexCache` now and again, or just delete the file and rebuild.
- **Save as `.xlsm`.** A `.xlsx` silently drops the code.
