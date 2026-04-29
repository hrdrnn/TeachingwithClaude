# Beaches Bucks Automation — Setup Guide

This package creates a Beaches Bucks workflow similar to the Attendance follow-up workbook.

## Files included

- `BeachesBucks_AutoBuildAndDraft_template.xlsx`  
  Workbook shell with Home, Settings, TeacherDirectory, RawImport, CleanedLog, Review, Preview, MasterLog, GradeSummary, Dashboard, MissingTeachers, NonContactSkipped, and RunLog sheets.

- `BeachesBucksAuto.bas`  
  VBA module for importing Beaches Bucks logs, deduplicating rows, calculating school weeks, building summaries, and drafting Outlook emails.

## First setup

1. Open `BeachesBucks_AutoBuildAndDraft_template.xlsx`.
2. Save As: `BeachesBucks_AutoBuildAndDraft.xlsm`.
3. Press `Alt + F11`.
4. In the VBA editor, right-click the workbook project.
5. Choose `Import File...`.
6. Import `BeachesBucksAuto.bas`.
7. Save the workbook.

## Add buttons

On the Home sheet, add Form Control buttons and assign:

- `RunFullProcess`
- `ConfirmAndDraft`
- `OpenSettings`
- `OpenLogWorkbook`
- `RefreshDashboard`

## Settings to update

Go to the Settings sheet and update:

- `WatchFolder` — folder where you save `Beaches Bucks_Log_YYYYMMDD_HHMMSS.csv`
- `ArchiveFolder` — optional folder for processed logs
- `MinimumWeeklyPoints` — default is `1`, which flags zero-givers only
- `DryRun` — keep as `TRUE` for first tests
- `ArchiveAfterRun` — keep as `FALSE` until you are confident

## TeacherDirectory

The workbook has been pre-filled with the Beaches Bucks teacher codes found in your sample log.

Complete the missing details:

- `Contact?`
- `FirstName`
- `LastName`
- `DisplayName`
- `Email`
- `Role`
- `ExclusionReason`

Use `Contact? = No` for admin accounts, former staff, leftover IDs, or anyone you do not want contacted.

Important: to detect staff who gave zero Beaches Bucks, TeacherDirectory must include all active staff you expect to be giving Beaches Bucks. A teacher who is not in the log and not in TeacherDirectory cannot be flagged.

## Built-in rules

- Student ID is ignored.
- `Assigned By` is used as the Beaches Bucks teacher code.
- Exact duplicate log rows are collapsed.
- Negative points are excluded from totals and placed on the Review sheet.
- Dates are converted from UTC to Australia/Brisbane time.
- School weeks are calculated using:
  - Term 2: 20/04/2026 to 26/06/2026
  - Term 3: 13/07/2026 to 18/09/2026
  - Term 4: 06/10/2026 to 11/12/2026
- Composite classes are counted once for teacher totals.
- Year level is extracted from the Student Name field, not inferred from class code.

## Email wording

The draft email uses:

Hi [FirstName],

I’m touching base because your Beaches Bucks total for [WeekLabel] was [Total]. This is just a friendly reminder in case you forgot about it, or if you need some support around Beaches Bucks, I'd be happy to help.

Kind Regard,  
Hayden Worlein

## Recommended first run

1. Set `DryRun` to `TRUE`.
2. Put a Beaches Bucks log CSV into the WatchFolder.
3. Click `RunFullProcess`.
4. Check:
   - CleanedLog
   - Review
   - Preview
   - MissingTeachers
   - NonContactSkipped
5. Fill TeacherDirectory gaps.
6. Run again.
7. When correct, set `DryRun` to `FALSE`.
8. Click `ConfirmAndDraft`.
9. Check Outlook Drafts before sending.

