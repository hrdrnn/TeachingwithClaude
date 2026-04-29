#Requires -Version 5.1
<#
.SYNOPSIS
    Installation wizard for Beaches Bucks V2.
    Builds the workbook, configures your Watch Folder, and sets up your Settings.
.DESCRIPTION
    Run this once on a new machine. If you need to re-configure, run it again —
    it will rebuild the workbook from source with your updated answers.
#>

Set-StrictMode -Off
$ErrorActionPreference = "Stop"

# ── Banner ───────────────────────────────────────────────────────────────────
Clear-Host
Write-Host ""
Write-Host "  +==============================================+" -ForegroundColor Cyan
Write-Host "  |      Beaches Bucks V2  --  Installer        |" -ForegroundColor Cyan
Write-Host "  +==============================================+" -ForegroundColor Cyan
Write-Host ""
Write-Host "  This wizard builds the workbook and writes your settings." -ForegroundColor White
Write-Host "  Takes about 30 seconds. Press Ctrl+C at any time to cancel." -ForegroundColor Gray
Write-Host ""

# ── Check Excel ──────────────────────────────────────────────────────────────
Write-Host "Checking prerequisites..." -ForegroundColor DarkGray
$xlTest = $null
try {
    $xlTest = New-Object -ComObject Excel.Application
    $xlTest.Quit()
    Write-Host "  [OK] Microsoft Excel found." -ForegroundColor Green
} catch {
    Write-Host ""
    Write-Host "  [ERROR] Microsoft Excel is not installed or not accessible." -ForegroundColor Red
    Write-Host "  Excel is required to use Beaches Bucks V2." -ForegroundColor Red
    Write-Host ""
    Read-Host "  Press Enter to exit"
    exit 1
} finally {
    if ($xlTest) {
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xlTest) | Out-Null } catch {}
    }
    [GC]::Collect()
}

$BasPath    = Join-Path $PSScriptRoot "BeachesBucksV2.bas"
$BuildScript = Join-Path $PSScriptRoot "Build-BeachesBucksV2.ps1"

if (-not (Test-Path $BasPath)) {
    Write-Host "  [ERROR] BeachesBucksV2.bas not found in $PSScriptRoot" -ForegroundColor Red
    Write-Host "  Make sure Install.ps1 is in the same folder as the other files." -ForegroundColor Red
    Read-Host "  Press Enter to exit"
    exit 1
}

# ── Step 1 — Watch Folder ────────────────────────────────────────────────────
Write-Host ""
Write-Host "  Step 1 / 4 - Watch Folder" -ForegroundColor Yellow
Write-Host "  ──────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host "  The folder where you drop your Beaches Bucks CSV exports." -ForegroundColor White
Write-Host "  The workbook checks this folder every time you click Run Full Process." -ForegroundColor White
Write-Host ""

$defaultWatch = Join-Path $PSScriptRoot "CSVs"
Write-Host "  Default: $defaultWatch" -ForegroundColor DarkGray
$watchInput = Read-Host "  Watch folder path (Enter for default)"
if ([string]::IsNullOrWhiteSpace($watchInput)) {
    $watchFolder = $defaultWatch
} else {
    $watchFolder = $watchInput.Trim('"').Trim("'").TrimEnd('\')
}

if (-not (Test-Path $watchFolder)) {
    Write-Host "  Folder does not exist: $watchFolder" -ForegroundColor DarkGray
    $create = Read-Host "  Create it now? (Y/n)"
    if ($create -notmatch '^[Nn]') {
        New-Item -ItemType Directory -Path $watchFolder -Force | Out-Null
        Write-Host "  Created: $watchFolder" -ForegroundColor Green
    } else {
        Write-Host "  Skipped — you can create it later and update WatchFolder in the Settings sheet." -ForegroundColor DarkGray
    }
}

# ── Step 2 — Sender Name ─────────────────────────────────────────────────────
Write-Host ""
Write-Host "  Step 2 / 4 - Sender Name" -ForegroundColor Yellow
Write-Host "  ──────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host "  Your name as it appears at the bottom of every reminder email." -ForegroundColor White
Write-Host ""

$senderInput = Read-Host "  Sender name (Enter = Hayden Worlein)"
$senderName  = if ([string]::IsNullOrWhiteSpace($senderInput)) { "Hayden Worlein" } else { $senderInput.Trim() }
Write-Host "  Using: $senderName" -ForegroundColor DarkGray

# ── Step 3 — Term Dates ──────────────────────────────────────────────────────
Write-Host ""
Write-Host "  Step 3 / 4 - School Term Dates" -ForegroundColor Yellow
Write-Host "  ──────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host "  Used to calculate week numbers in your reports. Format: dd/mm/yyyy" -ForegroundColor White
Write-Host "  Press Enter to keep the shown default for each date." -ForegroundColor DarkGray
Write-Host ""

function Read-Date($label, $default) {
    $v = Read-Host "  $label (Enter = $default)"
    if ([string]::IsNullOrWhiteSpace($v)) { $default } else { $v.Trim() }
}

$t2s = Read-Date "Term 2 start" "20/04/2026"
$t2e = Read-Date "Term 2 end  " "26/06/2026"
$t3s = Read-Date "Term 3 start" "13/07/2026"
$t3e = Read-Date "Term 3 end  " "18/09/2026"
$t4s = Read-Date "Term 4 start" "06/10/2026"
$t4e = Read-Date "Term 4 end  " "11/12/2026"

# ── Step 4 — Build & Configure ───────────────────────────────────────────────
Write-Host ""
Write-Host "  Step 4 / 4 - Building Workbook" -ForegroundColor Yellow
Write-Host "  ──────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host ""

$outputPath = Join-Path $PSScriptRoot "BeachesBucksV2.xlsm"

Write-Host "  Running build script..." -ForegroundColor DarkGray
& $BuildScript -OutputPath $outputPath -BasPath $BasPath
if ($LASTEXITCODE -and $LASTEXITCODE -ne 0) {
    Write-Host "  [ERROR] Build script failed. Check the output above." -ForegroundColor Red
    Read-Host "  Press Enter to exit"
    exit 1
}

Write-Host "  Patching settings..." -ForegroundColor DarkGray
$xl2 = New-Object -ComObject Excel.Application
$xl2.Visible       = $false
$xl2.DisplayAlerts = $false

try {
    $wb = $xl2.Workbooks.Open($outputPath)
    $ws = $wb.Sheets("Settings")

    $patches = @{
        WatchFolder  = $watchFolder
        SenderName   = $senderName
        Term2Start   = $t2s
        Term2End     = $t2e
        Term3Start   = $t3s
        Term3End     = $t3e
        Term4Start   = $t4s
        Term4End     = $t4e
    }

    $r = 2
    while ($ws.Cells($r, 1).Value2 -ne $null -and "$($ws.Cells($r, 1).Value2)" -ne "") {
        $key = "$($ws.Cells($r, 1).Value2)"
        if ($patches.ContainsKey($key)) {
            $ws.Cells($r, 2).Value2 = $patches[$key]
        }
        $r++
    }

    $wb.Save()
    $wb.Close($false)
    Write-Host "  [OK] Settings written." -ForegroundColor Green
} catch {
    Write-Host "  [WARN] Could not auto-patch settings: $($_.Exception.Message)" -ForegroundColor Yellow
    Write-Host "  Update WatchFolder and SenderName manually in the Settings sheet." -ForegroundColor Yellow
} finally {
    try { $xl2.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl2) | Out-Null } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

# ── Summary ──────────────────────────────────────────────────────────────────
Write-Host ""
Write-Host "  +==============================================+" -ForegroundColor Green
Write-Host "  |          Installation complete!             |" -ForegroundColor Green
Write-Host "  +==============================================+" -ForegroundColor Green
Write-Host ""
Write-Host "  Workbook    : $outputPath" -ForegroundColor White
Write-Host "  Watch folder: $watchFolder" -ForegroundColor White
Write-Host "  Sender name : $senderName" -ForegroundColor White
Write-Host ""
Write-Host "  Next steps:" -ForegroundColor Cyan
Write-Host "   1. Open BeachesBucksV2.xlsm and enable macros when prompted." -ForegroundColor White
Write-Host "   2. Fill in the TeacherDirectory tab (Contact?, Code, Name, Email)." -ForegroundColor White
Write-Host "   3. Drop a Beaches Bucks CSV into your Watch Folder." -ForegroundColor White
Write-Host "   4. Click  Run Full Process  on the Home tab." -ForegroundColor White
Write-Host "   5. Review Leaderboard, ZeroGivers, Preview." -ForegroundColor White
Write-Host "   6. Set DryRun = FALSE in Settings, then click  Confirm & Draft." -ForegroundColor White
Write-Host ""

$openNow = Read-Host "  Open the workbook now? (Y/n)"
if ($openNow -notmatch '^[Nn]') {
    Write-Host "  Opening..." -ForegroundColor DarkGray
    Start-Process $outputPath
}

Write-Host ""
