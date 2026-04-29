#Requires -Version 5.1
<#
.SYNOPSIS
    Builds BeachesBucksV2.xlsm from scratch via Excel COM.
    Creates all sheets, pre-fills Settings, formats TeacherDirectory,
    colours tabs, adds Home buttons, and imports the VBA module.
#>

param(
    [string]$OutputPath = "",
    [string]$BasPath    = ""
)

if (-not $OutputPath) { $OutputPath = Join-Path $PSScriptRoot "BeachesBucksV2.xlsm" }
if (-not $BasPath)    { $BasPath    = Join-Path $PSScriptRoot "BeachesBucksV2.bas"   }

Set-StrictMode -Off
$ErrorActionPreference = "Stop"

# ── Colour helper  (Excel stores RGB as R + G*256 + B*65536) ────
function col([int]$r,[int]$g,[int]$b){ $r + ($g -shl 8) + ($b -shl 16) }

$Navy   = col 31  78  121
$White  = col 255 255 255
$LGray  = col 242 242 242
$DGray  = col 64  64  64

# ── Start Excel ─────────────────────────────────────────────────
Write-Host "Starting Excel..."
$xl = New-Object -ComObject Excel.Application
$xl.Visible       = $false
$xl.DisplayAlerts = $false

# Enable VBA project object model access (required for auto-import)
$ver    = $xl.Version
$reg    = "HKCU:\Software\Microsoft\Office\$ver\Excel\Security"
$prevAV = (Get-ItemProperty $reg -Name AccessVBOM -EA SilentlyContinue).AccessVBOM
try { Set-ItemProperty $reg -Name AccessVBOM -Value 1 } catch {}

try {
    $wb = $xl.Workbooks.Add()

    # ── Create all sheets ────────────────────────────────────────
    Write-Host "Creating sheets..."
    $sheetOrder = @(
        "Home","Settings","TeacherDirectory","RawImport","CleanedLog",
        "Review","Preview","Leaderboard","ZeroGivers","MasterLog",
        "GradeSummary","MissingTeachers","NonContactSkipped","RunLog","Dashboard"
    )
    $wb.Sheets(1).Name = $sheetOrder[0]
    1..($sheetOrder.Count - 1) | ForEach-Object {
        $wb.Sheets.Add([Type]::Missing, $wb.Sheets($wb.Sheets.Count)) | Out-Null
        $wb.Sheets($wb.Sheets.Count).Name = $sheetOrder[$_]
    }

    # ── Tab colours ──────────────────────────────────────────────
    $tabCols = @{
        Home              = $Navy
        Settings          = $Navy
        TeacherDirectory  = $Navy
        RawImport         = col 189 215 238
        CleanedLog        = col 198 239 206
        Review            = col 255 199 206
        Preview           = col 255 235 156
        Leaderboard       = col 255 215 0
        ZeroGivers        = col 255 199 206
        MasterLog         = col 189 215 238
        GradeSummary      = col 189 215 238
        MissingTeachers   = col 255 235 156
        NonContactSkipped = col 217 217 217
        RunLog            = col 217 217 217
        Dashboard         = col 255 215 0
    }
    $tabCols.Keys | ForEach-Object { $wb.Sheets($_).Tab.Color = $tabCols[$_] }

    # ════════════════════════════════════════════════════════════
    # HOME
    # ════════════════════════════════════════════════════════════
    Write-Host "Building Home sheet..."
    $ws = $wb.Sheets("Home")

    # Title bar
    $r = $ws.Range("A1:G1")
    $r.Merge() | Out-Null
    $r.Value2                = "Beaches Bucks V2"
    $r.Font.Bold             = $true
    $r.Font.Size             = 20
    $r.Font.Color            = $White
    $r.Interior.Color        = $Navy
    $r.HorizontalAlignment   = -4108   # xlCenter
    $r.VerticalAlignment     = -4108   # xlCenter
    $ws.Rows(1).RowHeight    = 44

    # Subtitle
    $r = $ws.Range("A2:G2")
    $r.Merge() | Out-Null
    $r.Value2              = "Import  ·  Rank  ·  Remind  ·  Recognise"
    $r.Font.Italic         = $true
    $r.Font.Size           = 10
    $r.Font.Color          = $Navy
    $r.HorizontalAlignment = -4108
    $ws.Rows(2).RowHeight  = 22
    $ws.Rows(3).RowHeight  = 14

    # Buttons  (xlButtonControl = 0)
    @(
        [pscustomobject]@{ Label="Run Full Process";  Macro="RunFullProcess";  Left=60;  Top=72;  W=170; H=34 }
        [pscustomobject]@{ Label="Confirm & Draft";   Macro="ConfirmAndDraft"; Left=60;  Top=116; W=170; H=34 }
        [pscustomobject]@{ Label="Refresh Dashboard"; Macro="RefreshDashboard";Left=248; Top=72;  W=170; H=34 }
        [pscustomobject]@{ Label="Open Settings";     Macro="OpenSettings";    Left=248; Top=116; W=170; H=34 }
        [pscustomobject]@{ Label="Grade Report";      Macro="ShowGradeReport"; Left=60;  Top=160; W=358; H=34 }
    ) | ForEach-Object {
        $btn = $ws.Shapes.AddFormControl(0, $_.Left, $_.Top, $_.W, $_.H)
        $btn.OnAction = $_.Macro
        try {
            $chars = $btn.TextFrame.Characters(1, [Type]::Missing)
            $chars.Text      = $_.Label
            $chars.Font.Bold = $true
            $chars.Font.Size = 10
        } catch {
            try { $btn.TextFrame.Characters().Text = $_.Label } catch {}
        }
    }

    # Quick-start instructions
    $ws.Rows(8).RowHeight = 10
    @(
        "1.  Drop a Beaches Bucks CSV into WatchFolder.",
        "2.  Click Run Full Process.",
        "3.  Review ZeroGivers  ·  Leaderboard  ·  Preview.",
        "4.  Set DryRun = FALSE in Settings.",
        "5.  Click Confirm & Draft — then check Outlook Drafts before sending.",
        "6.  Click Grade Report to filter leaders and zero givers by year level."
    ) | ForEach-Object -Begin { $row = 9 } -Process {
        $ws.Cells($row, 2).Value2     = $_
        $ws.Cells($row, 2).Font.Color = $DGray
        $ws.Cells($row, 2).Font.Size  = 9
        $ws.Rows($row).RowHeight      = 16
        $row++
    }

    $ws.Columns("A").ColumnWidth = 3
    $ws.Columns("B").ColumnWidth = 58

    # ════════════════════════════════════════════════════════════
    # SETTINGS
    # ════════════════════════════════════════════════════════════
    Write-Host "Building Settings sheet..."
    $ws = $wb.Sheets("Settings")

    # Header row
    @(1,2,3) | ForEach-Object {
        $ws.Cells(1,$_).Font.Bold      = $true
        $ws.Cells(1,$_).Font.Color     = $White
        $ws.Cells(1,$_).Interior.Color = $Navy
    }
    $ws.Cells(1,1).Value2    = "Key"
    $ws.Cells(1,2).Value2    = "Value"
    $ws.Cells(1,3).Value2    = "Notes"
    $ws.Rows(1).RowHeight    = 18

    $settingsData = @(
        ("WatchFolder",               "",                         "Full path to folder containing Beaches Bucks CSV exports"),
        ("SenderName",                "Hayden Worlein",           "Your name as it appears in the email sign-off"),
        ("SourceFilePattern",         "Beaches Bucks_Log_*.csv",  "Filename wildcard — do not change unless the export filename changes"),
        ("ArchiveFolder",             "",                         "Optional — folder to move CSVs after a confirmed run"),
        ("MinimumWeeklyPoints",       "1",                        "Teachers below this total are flagged. 1 = flag zero-givers only."),
        ("DryRun",                    "TRUE",                     "TRUE = preview only, no Outlook drafts created. Set FALSE when ready."),
        ("ArchiveAfterRun",           "FALSE",                    "Set TRUE to automatically move the source CSV after Confirm and Draft"),
        ("UseOutlookDefaultSignature","TRUE",                     "TRUE = appends your Outlook signature to each draft"),
        ("EmailSubjectPrefix",        "Beaches Bucks",            "Prefix applied to all email subjects"),
        ("SendTopRecognition",        "FALSE",                    "Set TRUE to also draft a recognition email for the top 3 teachers each week"),
        ("FilterGrade",               "",                         "Leave blank for all grades. Set e.g. Year 10 to process one grade only."),
        ("Term2Start",                "20/04/2026",               ""),
        ("Term2End",                  "26/06/2026",               ""),
        ("Term3Start",                "13/07/2026",               ""),
        ("Term3End",                  "18/09/2026",               ""),
        ("Term4Start",                "06/10/2026",               ""),
        ("Term4End",                  "11/12/2026",               "")
    )

    $r = 2
    foreach ($row in $settingsData) {
        $ws.Cells($r,1).Value2     = $row[0]
        $ws.Cells($r,2).Value2     = $row[1]
        $ws.Cells($r,3).Value2     = $row[2]
        $ws.Cells($r,1).Font.Bold  = $true
        if ($r % 2 -eq 0) { $ws.Range("A${r}:C${r}").Interior.Color = $LGray }
        $r++
    }

    $ws.Columns(1).ColumnWidth = 30
    $ws.Columns(2).ColumnWidth = 30
    $ws.Columns(3).ColumnWidth = 60

    # ════════════════════════════════════════════════════════════
    # TEACHER DIRECTORY
    # ════════════════════════════════════════════════════════════
    Write-Host "Building TeacherDirectory sheet..."
    $ws = $wb.Sheets("TeacherDirectory")

    $tdHeaders = @("Contact?","BeachesBucksCode","Role","FirstName","LastName","DisplayName","Email","GradesTaught","ExclusionReason")
    $tdWidths  = @(10,        20,                14,    14,          14,        22,            32,     16,            28)

    for ($c = 1; $c -le $tdHeaders.Count; $c++) {
        $ws.Cells(1,$c).Value2         = $tdHeaders[$c-1]
        $ws.Cells(1,$c).Font.Bold      = $true
        $ws.Cells(1,$c).Font.Color     = $White
        $ws.Cells(1,$c).Interior.Color = $Navy
        $ws.Columns($c).ColumnWidth    = $tdWidths[$c-1]
    }
    $ws.Rows(1).RowHeight = 18
    $ws.Range("A1:I1").AutoFilter() | Out-Null

    # Contact? dropdown validation
    try {
        $v = $ws.Range("A2:A500").Validation
        $v.Delete()
        $v.Add(3, 1, 1, "Yes,No") | Out-Null   # 3 = xlValidateList
        $v.IgnoreBlank    = $true
        $v.InCellDropdown = $true
    } catch {}

    # ════════════════════════════════════════════════════════════
    # DASHBOARD placeholder
    # ════════════════════════════════════════════════════════════
    $ws = $wb.Sheets("Dashboard")
    $t  = $ws.Range("A1:D1")
    $t.Merge()  | Out-Null
    $t.Value2            = "Beaches Bucks Dashboard"
    $t.Font.Bold         = $true
    $t.Font.Size         = 14
    $t.Font.Color        = $Navy
    $ws.Rows(1).RowHeight = 28
    $ws.Range("A2").Value2      = "Run the process to populate this sheet."
    $ws.Range("A2").Font.Italic = $true
    $ws.Range("A2").Font.Color  = col 128 128 128
    $ws.Columns("A").ColumnWidth = 40

    # ════════════════════════════════════════════════════════════
    # VBA — try Import(), fall back to AddFromString
    # ════════════════════════════════════════════════════════════
    Write-Host "Importing VBA module..."
    $vbaOk = $false

    try {
        $wb.VBProject.VBComponents.Import($BasPath) | Out-Null
        $vbaOk = $true
        Write-Host "  VBA imported via Import()."
    } catch {
        Write-Warning "  Import() failed ($($_.Exception.Message)) — trying AddFromString..."
        try {
            $code = Get-Content $BasPath -Raw
            # Strip the Attribute VB_Name line that the .bas file carries
            $code = $code -replace '(?m)^Attribute VB_Name\s*=\s*"[^"]*"\r?\n?',''
            $mod  = $wb.VBProject.VBComponents.Add(1)   # 1 = vbext_ct_StdModule
            $mod.Name = "BeachesBucksV2"
            $cm   = $mod.CodeModule
            if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1,$cm.CountOfLines) }
            $cm.AddFromString($code) | Out-Null
            $vbaOk = $true
            Write-Host "  VBA added via AddFromString."
        } catch {
            Write-Warning "  AddFromString also failed: $($_.Exception.Message)"
        }
    }

    # ════════════════════════════════════════════════════════════
    # SAVE
    # ════════════════════════════════════════════════════════════
    Write-Host "Saving..."
    if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }
    $wb.SaveAs($OutputPath, 52)    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.Close($false)

    Write-Host ""
    Write-Host "Done: $OutputPath" -ForegroundColor Green

    if (-not $vbaOk) {
        Write-Host ""
        Write-Host "VBA was not imported automatically." -ForegroundColor Yellow
        Write-Host "To import manually:" -ForegroundColor Yellow
        Write-Host "  1. Open the workbook and press Alt+F11" -ForegroundColor Yellow
        Write-Host "  2. Right-click the project > Import File" -ForegroundColor Yellow
        Write-Host "  3. Select BeachesBucksV2.bas" -ForegroundColor Yellow
    }

} catch {
    Write-Host ""
    Write-Error "Build failed: $($_.Exception.Message)"
} finally {
    # Restore VBA access registry setting
    if ($null -ne $prevAV) {
        try { Set-ItemProperty $reg -Name AccessVBOM -Value $prevAV } catch {}
    } else {
        try { Remove-ItemProperty $reg -Name AccessVBOM -EA SilentlyContinue } catch {}
    }
    try { $xl.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
