// Build SETUP_GUIDE.docx
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, PageOrientation, LevelFormat, HeadingLevel,
  BorderStyle, WidthType, ShadingType, Header, Footer, PageNumber,
  TabStopType, TabStopPosition, PageBreak
} = require('docx');

const NAVY = "1F3A5F";
const TEAL = "2A9D8F";
const ORANGE = "E76F51";
const SAND = "F4E1C1";
const CREAM = "FAF6F0";
const RED = "C62828";

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

const T = (text, opts = {}) => new TextRun({ text, font: "Calibri", ...opts });
const P = (children, opts = {}) =>
  new Paragraph({ children: Array.isArray(children) ? children : [children], spacing: { after: 120 }, ...opts });

// Heading helpers
const H1 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text, font: "Calibri", size: 32, bold: true, color: NAVY })],
  spacing: { before: 360, after: 180 }
});
const H2 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  children: [new TextRun({ text, font: "Calibri", size: 26, bold: true, color: TEAL })],
  spacing: { before: 280, after: 140 }
});
const H3 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  children: [new TextRun({ text, font: "Calibri", size: 22, bold: true, color: NAVY })],
  spacing: { before: 200, after: 100 }
});

// Bullet
const bullet = (text, level = 0) => new Paragraph({
  numbering: { reference: "bullets", level },
  children: [T(text)],
  spacing: { after: 80 }
});
// Numbered
const num = (text) => new Paragraph({
  numbering: { reference: "numbers", level: 0 },
  children: [T(text)],
  spacing: { after: 100 }
});

// Code/path block
const code = (text) => new Paragraph({
  shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
  children: [new TextRun({ text, font: "Consolas", size: 18, color: "333333" })],
  spacing: { before: 60, after: 120 },
  indent: { left: 360 }
});

// Callout box (table with one cell)
const callout = (title, lines, color = TEAL) => new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [9360],
  rows: [new TableRow({
    children: [new TableCell({
      width: { size: 9360, type: WidthType.DXA },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 24, color },
        bottom: { style: BorderStyle.SINGLE, size: 4, color },
        left: { style: BorderStyle.SINGLE, size: 24, color },
        right: { style: BorderStyle.SINGLE, size: 4, color },
      },
      shading: { fill: CREAM, type: ShadingType.CLEAR },
      margins: { top: 200, bottom: 200, left: 240, right: 240 },
      children: [
        new Paragraph({
          children: [new TextRun({ text: title, bold: true, size: 22, color, font: "Calibri" })],
          spacing: { after: 120 }
        }),
        ...lines.map(line => new Paragraph({
          children: [new TextRun({ text: line, font: "Calibri", size: 20 })],
          spacing: { after: 80 }
        }))
      ]
    })]
  })]
});

// Build document
const sections = [];

const headerPara = new Paragraph({
  children: [new TextRun({ text: "ATTENDANCE AUTOMATION — SETUP GUIDE", font: "Calibri", size: 18, color: NAVY })],
  alignment: AlignmentType.RIGHT
});
const footerPara = new Paragraph({
  children: [
    new TextRun({ text: "Page ", font: "Calibri", size: 18, color: "888888" }),
    new TextRun({ children: [PageNumber.CURRENT], font: "Calibri", size: 18, color: "888888" })
  ],
  alignment: AlignmentType.CENTER
});

const children = [];

// ===== Title page =====
children.push(new Paragraph({
  spacing: { before: 1200, after: 240 },
  alignment: AlignmentType.CENTER,
  children: [new TextRun({ text: "Attendance Inconsistencies", font: "Calibri", size: 56, bold: true, color: NAVY })]
}));
children.push(new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { after: 480 },
  children: [new TextRun({ text: "Auto-Draft Rebuild — Setup Guide", font: "Calibri", size: 36, color: TEAL })]
}));
children.push(new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { after: 720 },
  children: [new TextRun({ text: "A streamlined VBA workflow for flagging UA / UNJ / LC / LS marks, drafting follow-up emails, and maintaining a master register.", font: "Calibri", size: 22, italic: true, color: "555555" })]
}));

children.push(callout("WHAT YOU'LL DO IN THE NEXT 10 MINUTES", [
  "1.  Save the template workbook as macro-enabled (.xlsm).",
  "2.  Import a single VBA module (AttendanceAuto.bas).",
  "3.  Add two buttons on the Home sheet and assign the macros.",
  "4.  Set your folder paths on the Settings sheet.",
  "5.  Click RUN to do a dry-run test.",
], NAVY));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ===== What's in this folder =====
children.push(H1("1. What's in this folder"));
children.push(P(T("Three files have been created for you in C:\\Teaching with Claude\\Teaching\\AttendanceAutomation:")));

const fileTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [3200, 6160],
  rows: [
    new TableRow({
      tableHeader: true,
      children: [
        new TableCell({
          width: { size: 3200, type: WidthType.DXA },
          shading: { fill: NAVY, type: ShadingType.CLEAR },
          borders, margins: { top: 100, bottom: 100, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: "File", bold: true, color: "FFFFFF", font: "Calibri" })] })]
        }),
        new TableCell({
          width: { size: 6160, type: WidthType.DXA },
          shading: { fill: NAVY, type: ShadingType.CLEAR },
          borders, margins: { top: 100, bottom: 100, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: "What it is", bold: true, color: "FFFFFF", font: "Calibri" })] })]
        }),
      ]
    }),
    ...[
      ["AutoBuildAndDraft_template.xlsx", "The shell workbook (Home, Settings, Preview, Dashboard, RunLog, TeacherDirectory, MissingTeachers). Save-as .xlsm and import the VBA module."],
      ["AttendanceAuto.bas", "The full VBA logic — one module covering parsing, preview, drafting, logging, and dashboard refresh."],
      ["InconsistencyLog.xlsx", "Empty master register. Goes wherever you point LogWorkbookPath. Filterable Excel table."],
    ].map(([f, d], i) => new TableRow({
      children: [
        new TableCell({
          width: { size: 3200, type: WidthType.DXA },
          shading: { fill: i % 2 === 0 ? CREAM : "FFFFFF", type: ShadingType.CLEAR },
          borders, margins: { top: 100, bottom: 100, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: f, font: "Consolas", size: 18 })] })]
        }),
        new TableCell({
          width: { size: 6160, type: WidthType.DXA },
          shading: { fill: i % 2 === 0 ? CREAM : "FFFFFF", type: ShadingType.CLEAR },
          borders, margins: { top: 100, bottom: 100, left: 120, right: 120 },
          children: [new Paragraph({ children: [T(d, { size: 20 })] })]
        }),
      ]
    }))
  ]
});
children.push(fileTable);
children.push(P(T("")));

// ===== STEP 1 =====
children.push(H1("2. Save the workbook as macro-enabled"));
children.push(num("Open AutoBuildAndDraft_template.xlsx."));
children.push(num("File → Save As → choose Excel Macro-Enabled Workbook (*.xlsm)."));
children.push(num("Name it AutoBuildAndDraft.xlsm and save it next to InconsistencyLog.xlsx (e.g. in your existing Attendance Email Drafts folder)."));
children.push(num("If Excel shows a security warning, click Enable Content."));

children.push(callout("Why .xlsm?", [
  "VBA macros only run in macro-enabled workbooks. The template was built as .xlsx so I could create it from outside Excel — converting on first save is the cleanest path.",
], TEAL));

// ===== STEP 2 =====
children.push(H1("3. Import the VBA module"));
children.push(num("With AutoBuildAndDraft.xlsm open, press Alt + F11 to open the VBA editor."));
children.push(num("In the Project pane (top-left), find VBAProject (AutoBuildAndDraft.xlsm)."));
children.push(num("Right-click on it → Import File…"));
children.push(num("Browse to AttendanceAuto.bas and click Open."));
children.push(num("You should now see Modules → AttendanceAuto in the Project pane."));
children.push(num("Press Ctrl + S to save. Confirm to keep the .xlsm format."));

// ===== STEP 3 =====
children.push(H1("4. Add the buttons on the Home sheet"));
children.push(P(T("The macro file has placeholders for two buttons. To wire them up:")));
children.push(H3("Button 1: RUN"));
children.push(num("Go to the Home sheet."));
children.push(num("Developer tab → Insert → Button (Form Control)."));
children.push(P([T("If the Developer tab isn't visible: File → Options → Customize Ribbon → tick "), T("Developer", { bold: true }), T(".")]));
children.push(num("Drag a rectangle in row 5 or 6 (just above the green block)."));
children.push(num("In the Assign Macro dialog, choose RunFullProcess → OK."));
children.push(num("Right-click the button → Edit Text → label it ▶ RUN."));

children.push(H3("Button 2: CONFIRM & DRAFT"));
children.push(num("Insert → Button (Form Control) again."));
children.push(num("Place it next to the RUN button."));
children.push(num("Assign macro: ConfirmAndDraft."));
children.push(num("Label: ✓ CONFIRM & DRAFT."));

children.push(callout("Optional extra buttons", [
  "OpenLogWorkbook → opens InconsistencyLog.xlsx for filtering.",
  "OpenSettings → jumps to the Settings sheet.",
  "RefreshDashboard → re-aggregates the Dashboard from the log without re-running.",
], TEAL));

// ===== STEP 4 =====
children.push(H1("5. Configure the Settings sheet"));
children.push(P(T("Switch to the Settings sheet and update the values in column C. The defaults are pre-filled from the old macro's behaviour, so usually you'll only change folder paths.")));

const settingsTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [2200, 4200, 2960],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["Setting", "What it controls", "Notes"].map(h => new TableCell({
        width: { size: h === "Setting" ? 2200 : (h === "Notes" ? 2960 : 4200), type: WidthType.DXA },
        shading: { fill: TEAL, type: ShadingType.CLEAR },
        borders, margins: { top: 100, bottom: 100, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, color: "FFFFFF", font: "Calibri" })] })]
      }))
    }),
    ...[
      ["WatchFolder", "Where you save downloaded Inconsistencies_*.xls files.", "The macro picks the newest file."],
      ["ArchiveFolder", "Where processed files are moved.", "Auto-created if missing."],
      ["LogWorkbookPath", "Path to InconsistencyLog.xlsx.", "Macro appends here on every run."],
      ["FlagCodes", "Codes that trigger an email.", "Comma-separated. Default: UA,UNJ,LC,LS"],
      ["RepeatThreshold", "Min flags in window to count as repeat.", "Default 3"],
      ["RepeatWindowDays", "Rolling window for repeat detection.", "Default 14 days"],
      ["YourName", "Used in the email signature.", ""],
      ["EmailSignature", "Full signature appended to every draft.", "Use line breaks (Alt+Enter inside the cell)."],
      ["DryRun", "TRUE = parse + log only, no Outlook drafts.", "Useful for first test."],
    ].map(([k, v, n], i) => new TableRow({
      children: [k, v, n].map((cell, ci) => new TableCell({
        width: { size: ci === 0 ? 2200 : (ci === 2 ? 2960 : 4200), type: WidthType.DXA },
        shading: { fill: i % 2 === 0 ? CREAM : "FFFFFF", type: ShadingType.CLEAR },
        borders, margins: { top: 100, bottom: 100, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({
          text: cell,
          font: ci === 0 ? "Consolas" : "Calibri",
          size: 18,
          bold: ci === 0
        })] })]
      }))
    }))
  ]
});
children.push(settingsTable);
children.push(P(T("")));

// ===== STEP 5 =====
children.push(H1("6. First run — dry-run test"));
children.push(P(T("Always do a dry run first to confirm parsing works without sending anything.")));
children.push(num("On the Settings sheet, set DryRun to TRUE."));
children.push(num("Drop a recent Inconsistencies_*.xls file into your WatchFolder."));
children.push(num("Click ▶ RUN on the Home sheet."));
children.push(num("You should see a popup with a flag count, then the Preview sheet with each flagged row."));
children.push(num("Review the rows. Set Include = N for any you want to skip."));
children.push(num("Click ✓ CONFIRM & DRAFT."));
children.push(num("Because DryRun = TRUE, no Outlook drafts are created — but the rows are appended to InconsistencyLog.xlsx and the Dashboard is refreshed."));
children.push(num("Open InconsistencyLog.xlsx and check the rows look right."));
children.push(num("Once happy: set DryRun back to FALSE on the Settings sheet."));

// ===== STEP 6 =====
children.push(H1("7. Daily workflow once configured"));
children.push(num("Download today's Inconsistencies report into your WatchFolder."));
children.push(num("Open AutoBuildAndDraft.xlsm and click ▶ RUN."));
children.push(num("Skim the Preview sheet. Set Include = N for anything you don't want emailed."));
children.push(num("Click ✓ CONFIRM & DRAFT."));
children.push(num("Outlook drafts are created (one per teacher). Source file moves to Archive. Master log updates."));
children.push(num("Open Outlook → Drafts. Quickly skim each draft, then send."));

// ===== Improvements over the old macro =====
children.push(H1("8. What's improved over the old macro"));

const improvementsTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [3120, 3120, 3120],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["Capability", "Old macro", "New rebuild"].map(h => new TableCell({
        width: { size: 3120, type: WidthType.DXA },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        borders, margins: { top: 100, bottom: 100, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, color: "FFFFFF", font: "Calibri" })] })]
      }))
    }),
    ...[
      ["Header detection", "Brittle — failed often (\"Could not locate Student/Year/Date headers\")", "Searches first 20 rows for 'Student ID' and adapts to row position."],
      ["Session column detection", "Hard-coded column index", "Identifies session columns by content shape — works even if order changes."],
      ["Preview before drafts", "None — drafts created blindly", "Preview sheet with Include? Y/N column for last-mile control."],
      ["Master register", "None", "InconsistencyLog.xlsx — one row per flag, fully filterable Excel table."],
      ["Dashboard", "None", "KPIs + top-N teachers/students/codes + chart, refreshed each run."],
      ["Repeat-offender flagging", "None", "Counts students with N+ flags in rolling window."],
      ["Missing teacher handling", "Silent failure", "MissingTeachers sheet listing every code seen but not in the directory."],
      ["File archiving", "Files re-processed accidentally", "Auto-moves to Archive folder after successful run."],
      ["Run log", "Plain .log file", "RunLog sheet inside the workbook, with status colour-coded."],
      ["Dry-run mode", "None", "DryRun = TRUE flag for safe testing."],
      ["Email body", "Plain text with _x000D_ line breaks", "HTML email with summary table styled in your school's navy/sand."],
    ].map(([cap, old, neu], i) => new TableRow({
      children: [cap, old, neu].map(cell => new TableCell({
        width: { size: 3120, type: WidthType.DXA },
        shading: { fill: i % 2 === 0 ? CREAM : "FFFFFF", type: ShadingType.CLEAR },
        borders, margins: { top: 80, bottom: 80, left: 100, right: 100 },
        children: [new Paragraph({ children: [new TextRun({ text: cell, font: "Calibri", size: 18 })] })]
      }))
    }))
  ]
});
children.push(improvementsTable);
children.push(P(T("")));

// ===== Troubleshooting =====
children.push(H1("9. Troubleshooting"));
children.push(H3("\"No Inconsistencies file found in WatchFolder\""));
children.push(P(T("Open Settings and verify the WatchFolder path. The macro looks for files matching Inconsistencies*.xls.")));
children.push(H3("Outlook drafts don't appear"));
children.push(P(T("Outlook must be installed and signed in on this machine. The macro talks to Outlook via COM — if Outlook is closed, it'll launch it. Check the Drafts folder for the email account that Outlook opens by default.")));
children.push(H3("\"Required headers (Student ID / Student Name) not found\""));
children.push(P(T("This means the source file's structure has changed (new export format from OneSchool). Open the .xls in Excel and check the column headers — let me know if they've changed and I'll update the parser.")));
children.push(H3("Some teachers aren't getting drafts"));
children.push(P(T("Check the MissingTeachers sheet. Any TeacherCode listed there isn't in your TeacherDirectory sheet — add the email and re-run.")));
children.push(H3("Want to add or remove a flag code"));
children.push(P(T("Edit the FlagCodes setting. Comma-separated, no spaces. Example: UA,UNJ,LC,LS,CC")));

// ===== Customisation =====
children.push(H1("10. Customising further"));
children.push(P(T("All the logic lives in the AttendanceAuto module. Helpful spots if you want to tweak:")));
children.push(bullet("BuildEmailHTML — change the email wording or styling."));
children.push(bullet("FlagCodes setting — add/remove codes that trigger an email."));
children.push(bullet("RefreshDashboard — change which KPIs and rankings appear."));
children.push(bullet("RepeatThreshold / RepeatWindowDays — tune what counts as a repeat offender."));

children.push(callout("Where to ask for help", [
  "Drop AutoRun.log or any error message back into Cowork and I'll diagnose.",
  "If your Inconsistencies export format changes, share a sample file and I'll patch the parser.",
], ORANGE));

sections.push({
  properties: {
    page: {
      size: { width: 12240, height: 15840 },
      margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
    }
  },
  headers: { default: new Header({ children: [headerPara] }) },
  footers: { default: new Footer({ children: [footerPara] }) },
  children
});

const doc = new Document({
  styles: {
    default: { document: { run: { font: "Calibri", size: 22 } } }
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•",
        alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.",
        alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    ]
  },
  sections
});

Packer.toBuffer(doc).then(buf => {
  const out = "/sessions/intelligent-stoic-brown/mnt/Teaching/AttendanceAutomation/SETUP_GUIDE.docx";
  fs.writeFileSync(out, buf);
  console.log("Wrote: " + out + "  (" + buf.length + " bytes)");
});
