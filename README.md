# Teaching with Claude

A collection of Excel-based automation tools for teacher administrative workflows at North Brisbane Secondary High School.

## Tools Included

| Tool | Purpose |
|------|---------|
| [AttendanceAutomation](#attendanceautomation) | Flag attendance inconsistencies and draft Outlook emails to teachers |
| [BeachesBucks](#beachesbucks) | Track Beaches Bucks merit-giving and draft weekly reminders / recognition emails |
| [Assessment Email Generator](#assessment-email-generator) | Generate parent emails for assessment milestones |

---

## Requirements

- **Microsoft Excel** (2016 or later) with macros enabled
- **Microsoft Outlook** (desktop, for draft email creation)
- **Node.js** v18+ (Assessment Email Generator only)
- Windows 10 / 11

---

## Installation

**Git is not required.** Download everything as a ZIP directly from GitHub — no extra software needed.

### Option 1 — Download ZIP (recommended)

1. On this page, click the green **Code** button near the top-right of the file list.
2. Click **Download ZIP**.
3. Once the download finishes, right-click the ZIP file → **Extract All…** → choose a destination folder (e.g. `C:\TeachingTools\`).
4. Open the tool folder you want to use (see the individual guides below).

> The green **Code** button looks like this:
> ```
> [ <> Code ▼ ]   ← click this, then "Download ZIP"
> ```

### Option 2 — PowerShell one-liner (no Git, no browser needed)

Open **PowerShell** (search "PowerShell" in the Start menu) and paste this command:

```powershell
Invoke-WebRequest -Uri "https://github.com/hrdrnn/TeachingwithClaude/archive/refs/heads/main.zip" -OutFile "$env:USERPROFILE\Downloads\TeachingwithClaude.zip"; Expand-Archive -Path "$env:USERPROFILE\Downloads\TeachingwithClaude.zip" -DestinationPath "$env:USERPROFILE\Downloads\TeachingwithClaude"
```

This downloads and extracts the tools to `Downloads\TeachingwithClaude` automatically.

### Option 3 — Git clone (only if Git is already installed)

```
git clone https://github.com/hrdrnn/TeachingwithClaude.git
```

---

After downloading, open the tool you want to use and **enable macros** when prompted by Excel — all automation runs through VBA macros.

---

## AttendanceAutomation

Parses OneSchool HTML attendance export files, flags UA/UNJ/LC/LS codes, and drafts follow-up emails to classroom teachers.

### Quick start

1. Open `Teaching/AttendanceAutomation/AutoBuildAndDraft_template.xlsx`
2. **Save As** → Excel Macro-Enabled Workbook (`.xlsm`)
3. Open the VBA editor (Alt+F11) → Import `AttendanceAuto.bas`
4. Fill in the **Settings** sheet named ranges:

| Named range | Description | Example |
|-------------|-------------|---------|
| `set_WatchFolder` | Where OneSchool export files are saved | `C:\Attendance\Watch\` |
| `set_ArchiveFolder` | Where processed files are moved | `C:\Attendance\Archive\` |
| `set_LogWorkbookPath` | Full path to `InconsistencyLog.xlsx` | `C:\Attendance\InconsistencyLog.xlsx` |
| `set_FlagCodes` | Comma-separated codes to flag | `UA,UNJ,LC,LS` |
| `set_YourName` | Your name for email signatures | `Hayden Worlein` |
| `set_EmailSignature` | Email sign-off text | `Kind regards,\nHayden` |
| `set_DryRun` | `TRUE` to preview without creating drafts | `TRUE` |
| `set_RepeatThreshold` | Flags in window to count as repeat offender | `3` |
| `set_RepeatWindowDays` | Rolling window for repeat detection (days) | `14` |
| `set_GradeFilter` | Year level(s) to analyse — blank = all | `10` or `10,11,12` |

5. Add your staff to the **TeacherDirectory** sheet (Code in col A, Email in col B).
6. Copy `InconsistencyLog.xlsx` to the path set in `set_LogWorkbookPath`.

### Workflow

```
Export file from OneSchool  →  Place in WatchFolder
→  Click RUN  →  Review Preview sheet
→  Click CONFIRM & DRAFT  →  Check Outlook Drafts  →  Send
```

### Buttons

| Button | Macro | Purpose |
|--------|-------|---------|
| RUN | `RunFullProcess` | Parse export, populate Preview |
| CONFIRM & DRAFT | `ConfirmAndDraft` | Log data and create Outlook drafts |
| Open Log | `OpenLogWorkbook` | Open InconsistencyLog.xlsx |
| Settings | `OpenSettings` | Jump to Settings sheet |
| Set Grade Filter | `SetGradeFilter` | Choose which year level(s) to analyse |
| Clear Grade Filter | `ClearGradeFilter` | Reset to all grades |
| Filter Preview | `FilterPreviewByGrade` | Filter the Preview sheet by grade |
| Filter Log | `FilterLogByGrade` | Filter InconsistencyLog.xlsx by grade |
| Reset Preview | `ResetPreview` | Clear preview without logging (wrong file) |
| Undo Last Import | `UndoLastImport` | Remove last confirmed import from log |

### Grade Filter

Use **Set Grade Filter** to restrict analysis to one or more year levels:
- Enter `10` to process Year 10 only
- Enter `10,11,12` to process multiple years
- Leave blank to process all grades

The filter is stored in `set_GradeFilter` on the Settings sheet and persists between runs.

### Undo / Reset

- **Reset Preview** — run this immediately after clicking RUN if you imported the wrong file. Clears the preview without writing anything to the log.
- **Undo Last Import** — run this after CONFIRM & DRAFT if you need to remove that batch from `InconsistencyLog.xlsx`. This deletes all rows matching the last run timestamp and cannot be reversed.

---

## BeachesBucks

Processes weekly Beaches Bucks CSV exports, identifies teachers who gave zero points, and drafts reminder and recognition emails.

### Quick start

1. Open `Teaching/BeachesBucks/Beaches Bucks Review/BeachesBucksV2.xlsm`
2. Fill in the **Settings** sheet and **TeacherDirectory** sheet.
3. Save the Beaches Bucks CSV to your `WatchFolder`.
4. Click **Run Full Process**, review, then **Confirm & Draft**.

See `BeachesBucksV2_SETUP_GUIDE.md` for the full setup guide.

---

## Assessment Email Generator

Generates three parent emails (Welcome, Assessment Commencing, Final Copy Due) as Word documents for any assessment task.

### Quick start

```bash
cd "Teaching/Assessment Email Generator"
npm install
node generate_emails.js assessment_data_template.json ./output
```

Edit `assessment_data_template.json` with your assessment details before running. See `HOW TO USE.md` for the full data schema.

---

## File structure

```
TeachingwithClaude/
├── Teaching/
│   ├── AttendanceAutomation/
│   │   ├── AttendanceAuto.bas          ← VBA module (import into your .xlsm)
│   │   ├── AutoBuildAndDraft_template.xlsx
│   │   ├── InconsistencyLog.xlsx
│   │   └── SETUP_GUIDE.docx
│   ├── BeachesBucks/
│   │   └── Beaches Bucks Review/
│   │       ├── BeachesBucksV2.bas
│   │       ├── BeachesBucksV2.xlsm     ← ready-to-use workbook
│   │       ├── BeachesBucksV2_SETUP_GUIDE.md
│   │       └── Build-BeachesBucksV2.ps1
│   └── Assessment Email Generator/
│       ├── generate_emails.js
│       ├── assessment_data_template.json
│       └── HOW TO USE.md
└── README.md
```

---

## Troubleshooting

**Macros are disabled** — Go to File → Options → Trust Center → Trust Center Settings → Macro Settings → Enable all macros (or Enable with notification).

**Outlook drafts not created** — Set `set_DryRun = FALSE` on the Settings sheet. Outlook must be open and signed in.

**"No file matching Inconsistencies_..."** — Check that `set_WatchFolder` path ends with a backslash and the file follows the naming pattern `Inconsistencies_YYYYMMDD_HHMMSS.xls`.

**"Could not update set_GradeFilter"** — Add a named range called `set_GradeFilter` on the Settings sheet manually: Formulas → Name Manager → New → Name: `set_GradeFilter`, Refers to: a cell on the Settings sheet.

**Teacher code shows on MissingTeachers sheet** — Add the teacher's code and email to the TeacherDirectory sheet, then re-run.
