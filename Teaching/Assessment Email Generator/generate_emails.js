/**
 * Assessment Email Generator — Hayden Worlein
 * ============================================
 * Generates 3 parent emails from a structured JSON data file.
 *
 * Usage:
 *   node generate_emails.js <data.json> [output_dir]
 *
 * Outputs:
 *   [ClassCode] - Email 1 - Welcome and Introduction.docx
 *   [ClassCode] - Email 2 - Assessment Commencing.docx
 *   [ClassCode] - Email 3 - Final Copy Due.docx
 */

const {
  Document, Packer, Paragraph, TextRun, AlignmentType, LevelFormat
} = require('docx');
const fs = require('fs');
const path = require('path');

// ─────────────────────────────────────────────────
// SCHOOL CONSTANTS
// ─────────────────────────────────────────────────
const TEACHER_NAME   = "Hayden Worlein";
const SCHOOL_SHORT   = "NBSHS";
const SCHOOL_PHONE   = "47517111";
const TEACHING_SINCE = "2022";

// ─────────────────────────────────────────────────
// HELPERS
// ─────────────────────────────────────────────────

/** Standard body paragraph */
function p(text, { bold = false } = {}) {
  return new Paragraph({
    spacing: { after: 160 },
    children: text
      ? [new TextRun({ text, bold, size: 22, font: "Calibri" })]
      : [],
  });
}

/** Empty spacer paragraph */
function blank() {
  return new Paragraph({ spacing: { after: 0 }, children: [] });
}

/** Bullet list item */
function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 80 },
    children: [new TextRun({ text, size: 22, font: "Calibri" })],
  });
}

/** Wrap children into a complete Document */
function makeDoc(children) {
  return new Document({
    numbering: {
      config: [{
        reference: "bullets",
        levels: [{
          level: 0,
          format: LevelFormat.BULLET,
          text: "•",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      }],
    },
    sections: [{
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
        },
      },
      children,
    }],
  });
}

/** Write a Document to disk and log */
async function save(doc, filepath) {
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(filepath, buffer);
  console.log(`  ✓  ${path.basename(filepath)}`);
}

// ─────────────────────────────────────────────────
// EMAIL 1 — WELCOME / INTRODUCTION
// ─────────────────────────────────────────────────
async function generateEmail1(data, outputDir) {
  const {
    classCode,
    yearLevel,
    subject       = "English",
    term          = "",
    topicDescription,
  } = data;

  const isTermOne = !term || /term\s*1/i.test(term);

  const emailSubject = isTermOne
    ? `Welcome to ${yearLevel} ${subject}!`
    : `Welcome back to ${yearLevel} ${subject} – ${term}`;

  const openingLine = isTermOne
    ? "I hope you're well."
    : "I hope you and your family enjoyed a restful break.";

  const signOff = isTermOne ? "Looking forward to a great year!" : "Looking forward to a great term!";

  const termRef = term || "this term";

  const children = [
    p(`Subject: ${emailSubject}`, { bold: true }),
    blank(),
    p("Dear Parents and Carers,"),
    blank(),
    p(openingLine),
    blank(),
    p(`I am writing to introduce myself as your child's ${yearLevel} ${subject} teacher. My name is ${TEACHER_NAME} and I have been at ${SCHOOL_SHORT} since ${TEACHING_SINCE}. It is a pleasure to be your child's teacher and I am excited for the term ahead.`),
    blank(),
    p(`I would like to encourage open lines of communication, and I am here to assist and address any questions or concerns you may have. Your insights into your child's learning style, strengths, and areas for growth are invaluable to me. Together, we can create an environment that nurtures their academic and personal development.`),
    blank(),
    p(`At the beginning of each lesson students will note what they are learning in their diaries. Additionally, students will note any homework in their diaries after each lesson. Please check these regularly for insights into class topics.`),
    blank(),
    p(`During ${termRef}, your student will be learning ${topicDescription}.`),
    blank(),
    p(`Please do not hesitate to contact me via email or phone if you have any concerns or questions.`),
    blank(),
    p(signOff),
    blank(),
    p(TEACHER_NAME),
    p(`${yearLevel} ${subject} Teacher`),
  ];

  const filename = `${classCode} - Email 1 - Welcome and Introduction.docx`;
  await save(makeDoc(children), path.join(outputDir, filename));
}

// ─────────────────────────────────────────────────
// EMAIL 2 — ASSESSMENT COMMENCING
// ─────────────────────────────────────────────────
async function generateEmail2(data, outputDir) {
  const {
    classCode,
    yearLevel,
    subject             = "English",
    unitFocus,
    assessmentDescription,
    draftDue            = "",
    finalDue            = "",
    checkpoints         = [],
    additionalDueDates  = [],
  } = data;

  const children = [
    p(`Subject: Upcoming Assessment – ${classCode}`, { bold: true }),
    blank(),
    p("Dear Parent/Caregiver,"),
    blank(),
    p(`I am writing to inform you that your student has an upcoming assessment task in ${yearLevel} ${subject}.`),
    blank(),
    p(unitFocus),
    blank(),
    p(assessmentDescription),
    blank(),
  ];

  // Drafting checkpoints (optional)
  if (checkpoints.length > 0) {
    children.push(p("To ensure students are on track to complete the assessment by the due date, the following drafting checkpoints have been set:"));
    children.push(blank());
    for (const cp of checkpoints) {
      children.push(bullet(cp));
    }
    children.push(blank());
  }

  // Due dates (optional)
  const hasDates = draftDue || finalDue || additionalDueDates.length > 0;
  if (hasDates) {
    children.push(p("The due dates are as follows:"));
    if (draftDue) children.push(bullet(`The Draft is due ${draftDue}`));
    if (finalDue) children.push(bullet(`The Final is due ${finalDue}`));
    for (const d of additionalDueDates) {
      children.push(bullet(d));
    }
    children.push(blank());
  }

  // Imperative closing
  const imperative = checkpoints.length > 0
    ? `It is imperative that students are engaged, seeking assistance as needed, and meeting the deadlines set in class. I will be in contact with you should your student not meet these drafting checkpoints or the due dates.`
    : `It is imperative that students are engaged, seeking assistance as needed, and meeting the deadlines set in class. I will be in contact with you should your student not meet these due dates.`;

  children.push(p(imperative));
  children.push(blank());
  children.push(p(`Thank you for your time in reading this email and for continually supporting our learners. If you have any questions or concerns, please do not hesitate to contact me via email or contact the school (${SCHOOL_PHONE}).`));

  const filename = `${classCode} - Email 2 - Assessment Commencing.docx`;
  await save(makeDoc(children), path.join(outputDir, filename));
}

// ─────────────────────────────────────────────────
// EMAIL 3 — FINAL COPY DUE
// ─────────────────────────────────────────────────
async function generateEmail3(data, outputDir) {
  const {
    classCode,
    yearLevel,
    subject        = "English",
    assessmentType,
    finalDue,
  } = data;

  const children = [
    p(`Subject: Final Copy Due – ${classCode}`, { bold: true }),
    blank(),
    p("Dear Parent/Caregiver,"),
    blank(),
    p(`I am writing to remind you that the Final Copy of your student's ${assessmentType} is due ${finalDue}.`),
    blank(),
    p(`Students have been working through the drafting process and have had the opportunity to receive feedback and refine their work. Please ensure your student has their final submission ready by the due date, as submitting on time is important to avoid any academic consequences.`),
    blank(),
    p(`If your student has not been meeting the drafting checkpoints, or if there are any concerns about their progress, I will have already been in contact with you. Please do not hesitate to reach out if you have any questions or concerns.`),
    blank(),
    p(`Thank you for your continued support of our learners. If you have any questions or concerns, please do not hesitate to contact me via email or contact the school (${SCHOOL_PHONE}).`),
  ];

  const filename = `${classCode} - Email 3 - Final Copy Due.docx`;
  await save(makeDoc(children), path.join(outputDir, filename));
}

// ─────────────────────────────────────────────────
// MAIN
// ─────────────────────────────────────────────────
(async () => {
  const args = process.argv.slice(2);
  if (args.length < 1) {
    console.error("Usage: node generate_emails.js <data.json> [output_dir]");
    process.exit(1);
  }

  const dataPath  = args[0];
  const outputDir = args[1] || ".";

  if (!fs.existsSync(dataPath)) {
    console.error(`Error: data file not found: ${dataPath}`);
    process.exit(1);
  }

  if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }

  const data = JSON.parse(fs.readFileSync(dataPath, 'utf8'));

  console.log(`\nGenerating emails for ${data.classCode}...\n`);

  await Promise.all([
    generateEmail1(data, outputDir),
    generateEmail2(data, outputDir),
    generateEmail3(data, outputDir),
  ]);

  console.log(`\nDone! Saved to: ${outputDir}\n`);
})();
