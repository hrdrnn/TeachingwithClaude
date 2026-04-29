# Beaches Bucks V2 — Setup Guide

This package processes Beaches Bucks logs, identifies zero-givers, surfaces the top 3 teachers per grade and school-wide, and drafts Outlook reminder and recognition emails.

## Files

- `BeachesBucksV2.xlsm` — the workbook, ready to open
- `BeachesBucksV2.bas` — VBA source (already imported into the workbook)
- `Build-BeachesBucksV2.ps1` — PowerShell script to regenerate the workbook from scratch if needed
- `BeachesBucksV2_SETUP_GUIDE.md` — this file

## Setup

The workbook is pre-built. There is no template to configure and no VBA to import manually.

1. Open `BeachesBucksV2.xlsm`.
2. Enable macros when prompted.
3. Go to the **Settings** sheet and fill in `WatchFolder`.
4. Go to **TeacherDirectory** and complete the staff list.
5. That is it — the workbook is ready to use.

## Settings sheet

Key in column A, Value in column B. The Notes column explains each setting.

The two values you must fill in before the first run:

- `WatchFolder` — full path to the folder where you save Beaches Bucks CSV exports
- `ArchiveFolder` — optional; folder to move CSVs after a confirmed run

Everything else has sensible defaults. Review these before going live:

| Key | Default | When to change |
|-----|---------|---------------|
| `MinimumWeeklyPoints` | `1` | Raise if you want to flag teachers below a higher threshold |
| `DryRun` | `TRUE` | Set `FALSE` when you are ready to create Outlook drafts |
| `ArchiveAfterRun` | `FALSE` | Set `TRUE` to automatically move the CSV after drafting |
| `SendTopRecognition` | `FALSE` | Set `TRUE` to also draft recognition emails for the top 3 teachers |
| `FilterGrade` | *(blank)* | Set e.g. `Year 10` to process one year level only; leave blank for all |
| `EmailSubjectPrefix` | `Beaches Bucks` | Prefix applied to all email subjects |
| `UseOutlookDefaultSignature` | `TRUE` | Appends your Outlook signature to each draft |

Term dates — update these each year:

| Key | Default |
|-----|---------|
| `Term2Start` / `Term2End` | `20/04/2026` — `26/06/2026` |
| `Term3Start` / `Term3End` | `13/07/2026` — `18/09/2026` |
| `Term4Start` / `Term4End` | `06/10/2026` — `11/12/2026` |

## TeacherDirectory sheet

Add one row per staff member. All columns are pre-headered with AutoFilter on.

| Column | Field | Notes |
|--------|-------|-------|
| A | Contact? | `Yes` or `No` — dropdown provided |
| B | BeachesBucksCode | Must match the `Assigned By` value in the CSV exactly |
| C | Role | Optional |
| D | FirstName | Used in the email salutation |
| E | LastName | |
| F | DisplayName | Full name for display in reports |
| G | Email | Outlook draft recipient |
| H | GradesTaught | e.g. `7, 8` or `Year 10` — shown in ZeroGivers and Preview |
| I | ExclusionReason | Shown in NonContactSkipped if Contact? = No |

Use `Contact? = No` for admin accounts, former staff, relief coordinators, or anyone you do not want contacted.

**Important:** to detect teachers who gave zero Beaches Bucks, every active staff member you expect to be giving them must be in TeacherDirectory. A teacher absent from both the log and TeacherDirectory cannot be flagged.

## Sheets at a glance

Sheets are colour-coded by purpose:

| Tab colour | Sheets |
|------------|--------|
| Navy | Home · Settings · TeacherDirectory |
| Blue | RawImport · MasterLog · GradeSummary |
| Green | CleanedLog |
| Red/pink | Review · ZeroGivers |
| Yellow | Preview · MissingTeachers |
| Gold | Leaderboard · Dashboard |
| Grey | NonContactSkipped · RunLog |

**Home** — buttons and quick-start checklist.

**Settings** — all configuration. Key in column A, Value in column B.

**TeacherDirectory** — staff list used to match codes, build emails, and detect zero-givers.

**RawImport** — the raw CSV pasted in on each run. Do not edit.

**CleanedLog** — deduplicated positive-point rows with Brisbane dates and school week labels applied.

**Review** — rows with negative points, excluded from all totals and flagged for manual review.

**Preview** — every row queued to become an Outlook draft. Review this before clicking Confirm & Draft.

**Leaderboard** — top 3 teachers per year level and school-wide, colour-coded gold/silver/bronze.

**ZeroGivers** — every `Contact? = Yes` teacher who recorded zero points for the week, highlighted red.

**MasterLog** — per-teacher, per-week, per-grade point totals. Appended on each run.

**GradeSummary** — ranked teacher totals broken down by year level.

**MissingTeachers** — codes found in the CSV that are not in TeacherDirectory.

**NonContactSkipped** — teachers excluded from emailing because `Contact? = No`.

**RunLog** — audit trail of every run with row counts and status.

**Dashboard** — summary view rebuilt automatically after each run.

## Built-in rules

- `Assigned By` is used as the teacher code. Student ID is ignored.
- Exact duplicate log rows are collapsed before processing.
- Negative points are excluded from all totals and placed on the Review sheet.
- Dates are converted from UTC to Australia/Brisbane time (+10:00).
- School weeks are calculated from the term start dates in Settings.
- Year level is extracted from the Student Name field, not inferred from class code.
- Composite classes are counted once per teacher.

## Email types

| Type | When it appears | Subject line |
|------|----------------|--------------|
| Zero Reminder | Teacher gave 0 points | `Beaches Bucks — Reminder: Term X, Week Y` |
| Low Reminder | Teacher gave > 0 but below MinimumWeeklyPoints | `Beaches Bucks — Follow-up: Term X, Week Y` |
| Top N Recognition | Teacher is top 3 overall and `SendTopRecognition = TRUE` | `Beaches Bucks — Great work! Term X, Week Y` |

In the Preview sheet, Zero Reminder rows are highlighted red and Recognition rows are highlighted green. Change column A (`Include?`) to `N` on any row you want to skip.

## Email wording

**Zero Reminder**

> Hi [FirstName],
>
> I noticed you haven't recorded any Beaches Bucks for [WeekLabel]. This is just a friendly check-in — if you need help getting started or there's been a technical issue, I'm happy to assist.
>
> Kind Regards,
> Hayden Worlein

**Low Reminder**

> Hi [FirstName],
>
> Your Beaches Bucks total for [WeekLabel] was [Total]. This is a friendly reminder in case it slipped your mind — or if you need any support, I'm happy to help.
>
> Kind Regards,
> Hayden Worlein

**Top 3 Recognition** *(requires `SendTopRecognition = TRUE`)*

> Hi [FirstName],
>
> I just wanted to let you know — you were in the top 3 for Beaches Bucks this week ([WeekLabel]) with [Total] points. Thank you for the great work recognising students!
>
> Kind Regards,
> Hayden Worlein

## Weekly workflow

1. Save the Beaches Bucks CSV export into `WatchFolder`.
2. Open the workbook and click **Run Full Process**.
3. Review:
   - **ZeroGivers** — teachers who gave nothing
   - **Leaderboard** — top 3 per grade and school-wide
   - **Preview** — all rows queued for drafting (red = zero reminder, green = recognition)
   - **MissingTeachers** — any codes not yet in TeacherDirectory
4. Add missing teachers to TeacherDirectory and run again if needed.
5. Set `DryRun` to `FALSE` in Settings.
6. Click **Confirm & Draft**.
7. Check Outlook Drafts before sending.

## Regenerating the workbook

If you need to rebuild the workbook from scratch (e.g. after corruption, or to apply changes to the VBA):

1. Open a PowerShell window in the folder containing these files.
2. Run: `.\Build-BeachesBucksV2.ps1`

This recreates `BeachesBucksV2.xlsm` with all sheets, settings, formatting, and VBA re-imported from `BeachesBucksV2.bas`. Any data in TeacherDirectory or Settings will need to be re-entered afterwards.
