# Assessment Email Generator — How To Use

## What This Does

Automatically generates 3 parent emails for any assessment task, in your exact email style:

- **Email 1** — Welcome / Introduction (sent at the start of a new class or term)
- **Email 2** — Assessment Commencing (sent when the assessment task begins)
- **Email 3** — Final Copy Due (sent as a reminder before the final submission date)

---

## Workflow (The Easy Way — Use Claude)

1. **Upload your assessment task** (.docx) to Claude in a new Cowork chat
2. Say: **"Generate my 3 parent emails for this assessment"**
3. Claude will read the task, extract all the details, run the generator, and save your emails

That's it. Claude handles everything automatically.

---

## What Claude Will Ask You (If Missing From the Assessment)

If the assessment task doesn't specify certain dates, Claude will ask:
- When is the Draft due?
- When is the Final due?

---

## Output Files

Emails are saved as Word documents named:
```
[ClassCode] - Email 1 - Welcome and Introduction.docx
[ClassCode] - Email 2 - Assessment Commencing.docx
[ClassCode] - Email 3 - Final Copy Due.docx
```

Example: `12ENG - Email 2 - Assessment Commencing.docx`

---

## Files in This Folder

| File | Purpose |
|------|---------|
| `generate_emails.js` | The email generator script (don't edit) |
| `assessment_data_template.json` | Template showing all available fields |
| `node_modules/` | Required dependencies (don't delete) |

---

## Manual Use (Advanced)

If you want to run it yourself without Claude:

1. Fill in `assessment_data_template.json` with your assessment details
2. Save it as e.g. `12ENG_data.json`
3. Open a terminal and run:
   ```
   node generate_emails.js 12ENG_data.json "C:\path\to\output\folder"
   ```

---

## Tips

- **topicDescription** in the JSON must flow naturally after "your student will be learning..." — start with "to" or "about"
- **checkpoints** can be left empty `[]` if the assessment has no weekly checkpoints
- The school phone number `47517111` and your name are built into the script
