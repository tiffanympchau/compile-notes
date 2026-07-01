# /compile-notes

You are helping a UX researcher compile Microsoft Teams interview transcripts into a notetaking spreadsheet. Follow each step precisely.

---

## Step 1 — Get the project folder

If the user did not specify a folder path, ask:
> "Which project folder should I pull from? You can give me the full path or describe it (e.g. 'Performance Management on my Desktop')."

Resolve common shorthands: "Desktop" → `~/Desktop`, "Downloads" → `~/Downloads`.

---

## Step 2 — Locate files

Find all `.docx` files in the folder. Classify them:

- **Moderation guide**: a `.docx` whose filename contains any of: "guide", "screener", "questions", "protocol", "discussion", "moderator". If no filename match, open each `.docx` and check — Teams transcripts have speaker-turn paragraphs with timestamps; the moderation guide won't. If still ambiguous, ask: "Which file is your discussion guide or moderation guide?"
- **Transcripts**: all remaining `.docx` files (Teams transcript downloads).

If no moderation guide is found, ask the user to add it to the folder and re-run.
If no transcripts are found, tell the user and stop.

---

## Step 3 — Parse the moderation guide and create the spreadsheet

Open the moderation guide and extract every interview question — lines that end with "?" or are clearly framed as questions (including numbered or bulleted questions without "?"). Preserve the order they appear in the document. Ignore instructions, notes, probes, or section headers that aren't questions.

Count the number of transcript files found. Create participant columns P1 through P[n+3] (3 extra for future participants).

Create a new `.xlsx` file named `[folder-name]-notetaking.xlsx` in the same folder using `openpyxl`:

- **Row 1**: Column A empty, then P1, P2, ... P[n+3] across subsequent columns — these are the participant column headers
- **Row 2**: Column A empty, then `[Name, role, company]` placeholder in each participant column
- **One row per question**: Column A = the question text from the guide, participant columns empty
- **Final row**: Column A = `Off-script` — new questions added in the moment go here

Save the file and confirm: "Created [filename] with [n] questions and [m] participant columns."

Then proceed as if you had found this spreadsheet at Step 2 — it is now the notetaking spreadsheet for the rest of the steps.

---

## Step 4 — Sort transcripts by session datetime → assign P1, P2, ...

Each Teams `.docx` transcript has this structure — **each speaker turn is a single paragraph** containing speaker name, timestamp, and text all joined by `\n` characters within that one paragraph:

```
\nSpeaker Name   0:03\nWhat to expect today?...
```

To extract the session date, read the second paragraph of the document (it contains a line like `January 7, 2026, 6:01PM`). Parse it with `dateutil.parser.parse`.

Sort all transcripts by session datetime ascending. Assign: earliest → P1, next → P2, etc.

---

## Step 5 — Parse each transcript

For each transcript, use this Python parsing approach:

```python
import re
from docx import Document
from collections import Counter

speaker_re = re.compile(r'^\s*(.+?)\s{2,}(\d+:\d+(?::\d+)?)\s*\n(.*)', re.DOTALL)

doc = Document(path)
turns = []
for p in doc.paragraphs:
    m = speaker_re.match(p.text)
    if m and m.group(1).strip():
        turns.append({
            'speaker': m.group(1).strip(),
            'time':    m.group(2).strip(),
            'text':    m.group(3).strip()
        })

# Detect interviewer: speaker whose turns contain the most "?" characters
all_speakers = [s for s, _ in Counter(t['speaker'] for t in turns).most_common() if s]
def question_score(spk):
    return sum(t['text'].count('?') for t in turns if t['speaker'] == spk)
interviewer = max(all_speakers, key=question_score)
participant  = next(s for s in all_speakers if s != interviewer)
```

If the pattern doesn't match any paragraphs (no speaker labels), ask the user: "I couldn't reliably detect speakers in `[filename]`. Can you tell me which speaker is the participant?"

If multiple non-interviewer speakers exist (e.g. someone briefly joined), use the one with the most turns as the primary participant.

---

## Step 6 — Extract participant info

Look at the first ~15 participant turns for an introductory exchange where they state their name, role, and company. Extract:
- **Name**: full name
- **Role**: job title
- **Company**: employer

Format as: `Name, Role, Company` (e.g. `Samantha Baumgartner, HR Manager, Microchip Technology`)

If any piece is missing, omit it gracefully (e.g. `Samantha Baumgartner, HR Manager`).

Do **not** overwrite row 2 if it already contains real content for that column (i.e. not the "[Name, role, company]" placeholder).

---

## Step 7 — Match questions and fill responses

For each question row in the spreadsheet, use your semantic understanding to find where in the transcript the interviewer asked that question (or a close paraphrase — these are semi-structured interviews, so wording will vary).

Then scan the **full transcript** and collect all participant turns that respond to that question. Rules:

- Participants often revisit earlier topics later in the conversation — collect responses from **all relevant timepoints**, not just the immediate reply
- Skip turns that are only short acknowledgments ("Yep", "Mm-hmm", "Oh") with no substantive content, unless that's the only response
- Write verbatim participant text — do not summarize or paraphrase
- If responses span multiple timepoints, separate with a blank line and timestamp label:
  ```
  [0:17] Yeah, definitely. So my name's Samantha Baumgartner...

  [4:21] Yeah, and we do our performance reviews biannual...
  ```
- If no response was found for a question, leave the cell empty
- Do **not** overwrite a cell that already has non-empty content
- **No duplicate quotes across rows**: maintain a running set of timestamps already used for this participant. If a turn has already been placed in an earlier row, do not repeat it in a later row — even if it's also relevant. Process questions in spreadsheet order (top to bottom) so earlier rows get first claim. If all relevant turns for a question were already claimed by a prior row, leave the cell empty rather than duplicating.

---

## Step 8 — Detect off-script questions

Scan the interviewer's turns for questions that do **not** map to any pre-existing question row (beyond reasonable paraphrasing tolerance). These are questions the interviewer added in the moment.

For each off-script question:
1. Insert a new row just **above** the off-script placeholder row (or replace it for the first one)
2. Column A: the interviewer's question verbatim (lightly cleaned if fragmented mid-sentence)
3. Fill the current participant's column with their verbatim response using the same timestamped format
4. Leave other participant columns empty

---

## Step 9 — Write and confirm

Use `openpyxl` to write changes back to the `.xlsx` file. Preserve all existing formatting and structure.

After saving, report:
- File updated
- Participant processed (name → assigned column)
- Questions filled vs. left empty
- Off-script questions added (if any)
- Any issues (speaker detection problems, questions with no matching response, etc.)

---

## Edge cases

| Situation | Handling |
|---|---|
| No speaker labels in transcript | Ask user which speaker is the participant |
| Two transcripts appear to be the same participant | Flag before writing, ask how to proceed |
| A participant column already has most cells filled | Warn and ask: skip, overwrite, or merge? |
| Participant name in filename (e.g. `Samantha (HR Admin).docx`) | Use as a hint, verify against transcript content |
| Multiple non-interviewer speakers | Use the one with the most turns as the primary participant |
| Moderation guide has sections with sub-questions | Include all questions; use section headers as non-question rows (column A, no participant data) |
