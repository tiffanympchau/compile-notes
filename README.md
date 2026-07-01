# compile-notes

A Claude Code slash command for UX researchers. Give it a folder of Microsoft Teams transcripts and a moderation guide — it creates a notetaking spreadsheet and fills in verbatim participant responses, question by question.

---

## What it does

1. **Reads your moderation guide** — extracts every interview question and builds the spreadsheet structure automatically (no pre-made template needed)
2. **Sorts transcripts by session date** — assigns P1, P2, P3... chronologically
3. **Detects interviewers and participants** automatically from speaker patterns
4. **Fills responses verbatim** — matches each spreadsheet question to what the participant said, across the full transcript (not just the immediate reply)
5. **Catches off-script questions** — questions the interviewer added in the moment get their own rows
6. **No duplicates** — each participant quote appears in exactly one row; earlier questions get first claim

---

## Setup

Put these files in one folder:

```
my-research-project/
├── moderation-guide.docx     ← your discussion guide (any name containing "guide", "screener", "questions", etc.)
├── transcript-session-1.docx ← Teams transcript downloads
├── transcript-session-2.docx
└── ...
```

Then run `/compile-notes` in Claude Code and point it at the folder.

---

## Output

A new file `[folder-name]-notetaking.xlsx` in the same folder:

| | P1 | P2 | P3 |
|---|---|---|---|
| | Name, Role, Company | Name, Role, Company | |
| Tell me about your current process for... | [0:04] Yeah so we typically... | | |
| What tools do you use? | [1:32] Mostly Excel and... [8:14] Oh and we also use... | | |
| Off-script | | | |

---

## Installation

Copy `compile-notes.md` into your `~/.claude/commands/` folder:

```bash
cp compile-notes.md ~/.claude/commands/
```

The `/compile-notes` command will be available in your next Claude Code session.

---

## Requirements

- [Claude Code](https://claude.ai/code)
- Python packages: `python-docx`, `openpyxl`, `python-dateutil`

```bash
pip install python-docx openpyxl python-dateutil
```
