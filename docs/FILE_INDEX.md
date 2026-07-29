# File Index - "Google" for a folder tree

Two VBA modules that crawl a root folder and everything underneath it, then
drop the result into a searchable Excel table: one row per file, a link that
opens the document, a link that opens the folder it lives in, the dates, and
the folder branch broken into levels so you can filter to a branch.

- `src/FileIndexBuilder.bas` - the crawler and the sheet builder
- `src/FileIndexSearch.bas` - the search function and the buttons

Windows Excel only. It uses `Scripting.FileSystemObject`, which does not
exist in Excel for Mac.

## Install (2 minutes)

1. Open a new workbook and save it as **Excel Macro-Enabled Workbook
   (`.xlsm`)**. A normal `.xlsx` throws the code away when you close it.
2. `Alt` + `F11` to open the VBA editor.
3. `File > Import File...` and pick **both** `FileIndexBuilder.bas` and
   `FileIndexSearch.bas`. They call each other, so you need the pair.
   (No file to import? Insert two modules and paste the contents in - just
   drop the first `Attribute VB_Name = ...` line, the editor adds that.)
4. `Alt` + `F11` back to Excel.
5. `Alt` + `F8`, run **BuildFileIndex**, and pick your root folder.

Everything else - the sheets, the table, the buttons, the slicers - gets
built for you.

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

Buttons for **Search**, **Clear search**, **Rebuild index** and **Refresh
(same folder)**, plus click-to-filter slicers for Type, Age, L1 and L2.
`Ctrl` + `Shift` + `F` searches, `Ctrl` + `Shift` + `D` clears.

**File Index** sheet - the results table (`tblFiles`):

| Column | Notes |
|---|---|
| File Name | |
| Open File | Click to open the document in whatever owns that file type. |
| Open Folder | Click to open the containing folder in Explorer. |
| Ext, Type | `xlsx` / `Excel`, `pdf` / `PDF`, and so on. |
| Size (KB) | |
| Date Modified, Date Created | |
| Modified Year | Handy for filtering a year in one click. |
| Age | `1. Today`, `2. Last 7 days` ... `7. Over 3 years`, as at build time. |
| Depth | 0 = sitting in the root folder. |
| L1 - L4 | The folder branch, one column per level. This is how you filter by branch. |
| Folder Path | Path relative to the root. |
| Full Path | The whole thing, for copying. |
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

## Re-running it

- **Rebuild index** re-asks for the folder.
- **Refresh (same folder)** re-crawls the folder recorded on the Search
  sheet. The index is a snapshot - files added since the last run are not in
  it until you refresh.

Both rebuild the table from scratch but leave whatever you typed in the
search boxes alone.

## Settings

Top of `FileIndexBuilder.bas`, then rebuild:

```vba
Private Const MAX_DEPTH As Long = 0                 ' 0 = go all the way down
Private Const INCLUDE_HIDDEN As Boolean = False     ' hidden / system files
Private Const FOLLOW_JUNCTIONS As Boolean = False   ' reparse points - can loop
Private Const SKIP_FOLDER_NAMES As String = "$RECYCLE.BIN|System Volume Information|node_modules|.git|.svn|__pycache__"
Private Const SKIP_EXTENSIONS As String = "tmp"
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

- **It is a snapshot.** Nothing updates itself. Refresh when you want current
  data.
- **Big trees take a while.** Roughly 20-60k files a minute over a local
  disk, a lot slower over VPN. The status bar counts up as it goes, and
  `Esc` stops it early and keeps whatever it had found.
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
  tells you; index a narrower root, or raise `MAX_DEPTH`... downward.
- **Links break if the files move.** They are plain paths, not tracked
  references.
- **Save as `.xlsm`.** A `.xlsx` silently drops the code.
