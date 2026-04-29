# Beaches Bucks V2

An Excel-based tracker for the Beaches Bucks student reward system. Import your weekly CSV export, automatically identify top teachers and zero-givers, draft Outlook reminder and recognition emails, and filter results by year level — all from a single workbook.

## What it does

- **Leaderboard** — top 3 teachers overall and per grade each week, with gold/silver/bronze colouring
- **Zero Givers** — teachers who gave no Beaches Bucks, with a streak counter (escalates to "ACTION REQUIRED" at 3+ weeks)
- **Grade Report** — one-click filter on the Dashboard: enter a year level, see its top 3 and zero givers
- **Outlook Drafts** — auto-drafted reminder and (optionally) recognition emails ready to review before sending
- **Persistent history** — MasterLog, Leaderboard, and ZeroGivers accumulate across every weekly run; re-running the same file is always safe

## Prerequisites

- Windows with **Microsoft Excel** (2016 or later, desktop version)
- **Outlook** desktop app (for draft email creation)
- PowerShell 5.1 or later (built into Windows 10/11)
- Macros must be enabled in Excel

## Quick install

1. Download and unzip this repository (green **Code** button → **Download ZIP**)
2. Right-click `Install.ps1` → **Run with PowerShell**
3. Follow the 4-step wizard:
   - Watch Folder — where you drop your CSV exports
   - Sender Name — your name for email sign-offs
   - Term dates — press Enter to keep the defaults
4. Enable macros when Excel opens the workbook

That's it. The workbook is ready to use.

> **If the script is blocked:** Right-click `Install.ps1` → Properties → tick **Unblock** → OK, then try again.
> Or run: `powershell -ExecutionPolicy Bypass -File Install.ps1`

## Weekly workflow

| Step | Action |
|------|--------|
| 1 | Export your Beaches Bucks log as CSV and drop it in the Watch Folder |
| 2 | Click **Run Full Process** on the Home tab |
| 3 | Review **Leaderboard**, **ZeroGivers**, and **Preview** |
| 4 | Set `DryRun = FALSE` in Settings when you're happy |
| 5 | Click **Confirm & Draft** — Outlook drafts appear in your Drafts folder |
| 6 | Review and send emails from Outlook |

Use the **Grade Report** button on Home to filter leaders and zero givers for a specific year level.

## Workbook tabs

| Tab | Colour | Purpose |
|-----|--------|---------|
| Home | Navy | Buttons and quick-start guide |
| Settings | Navy | All configuration (WatchFolder, DryRun, term dates, etc.) |
| TeacherDirectory | Navy | Staff list — fill this in first |
| Dashboard | Gold | Summary stats + top 3; Grade Report output |
| Leaderboard | Gold | Top 3 per week/grade — persists across runs |
| ZeroGivers | Red | Zero givers with streak counter — persists |
| Preview | Yellow | Email queue — tick/untick before drafting |
| MasterLog | Blue | Full historical point totals — persists |
| NonContactSkipped | Gray | Teachers excluded from emails (Contact? ≠ Yes) |
| RawImport | Blue | Current run only — CSV pasted here |
| CleanedLog | Green | Validated rows from current run |
| Review | Red | Rows needing attention (negative points, etc.) |
| GradeSummary | Blue | All-time rankings per year level |
| MissingTeachers | Yellow | Codes in the log not found in TeacherDirectory |
| RunLog | Gray | Audit trail of every run |

## Settings reference

| Key | Default | Notes |
|-----|---------|-------|
| WatchFolder | *(set by installer)* | Full path to your CSV folder |
| SenderName | Hayden Worlein | Name in email sign-offs |
| SourceFilePattern | `Beaches Bucks_Log_*.csv` | Filename wildcard |
| MinimumWeeklyPoints | 1 | Teachers below this are flagged |
| DryRun | TRUE | Set FALSE to create Outlook drafts |
| SendTopRecognition | FALSE | Set TRUE to also draft top-3 congratulations emails |
| UseOutlookDefaultSignature | TRUE | Appends your Outlook signature |
| EmailSubjectPrefix | Beaches Bucks | Prefix for all email subjects |
| FilterGrade | *(blank)* | Set e.g. `Year 10` to process one grade only |
| Term2Start … Term4End | 2026 dates | Update each year |

## Regenerating the workbook

If you update `BeachesBucksV2.bas` (e.g. to change email wording or add logic), rebuild the workbook:

```powershell
.\Build-BeachesBucksV2.ps1
```

This creates a fresh `BeachesBucksV2.xlsm`. Your historical data lives in the workbook, not the source files, so keep a backup of your `.xlsm` before regenerating.

## Files

| File | Purpose |
|------|---------|
| `Install.ps1` | Run once to build and configure the workbook |
| `Build-BeachesBucksV2.ps1` | Creates `BeachesBucksV2.xlsm` from scratch via Excel COM |
| `BeachesBucksV2.bas` | All VBA logic — edit this to customise behaviour |
| `BeachesBucksV2.xlsm` | Pre-built workbook (ready to use, or rebuild from source) |
| `BeachesBucksV2_SETUP_GUIDE.md` | Detailed setup and customisation guide |
