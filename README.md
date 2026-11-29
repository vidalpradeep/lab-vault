# Lab Vault

*Made by Vidal Pradeep*

A small Windows desktop app that keeps a **proper copy of every lab you do** and tracks whether you've **submitted it on Google Forms**.

Never lose lab code again, and never wonder "did I actually submit that one?" before an evaluation.

- Single Python file, **no dependencies** beyond the standard library (Tkinter)
- Your labs are stored as **real folders** you can browse in Explorer, not hidden inside a database
- One-click ZIP of a single lab, or a full backup with a submission checklist

---

## Features

- **One entry per lab:** course, lab title, date, due date, Google Form link, and notes (outputs, viva questions, what went wrong).
- **Submission tracking:** tick *"I submitted this on Google Forms"* and the app records the date and time you ticked it. Labs show as submitted, pending or overdue.
- **Real files on disk:** add files or whole folders; they are copied into `Documents\LabVault\<Course>\<date> - <title>\`. `node_modules`, `__pycache__`, `venv` and `.venv` are skipped automatically.
- **Built-in text/code editor:** paste code or write notes directly, with word wrap, a line/column indicator, and Ctrl+S to save.
- **Open the form:** jump straight to the lab's Google Form from the app.
- **Search** across courses, titles and notes.
- **ZIP this lab** or **Back up everything**, which includes a `SUBMISSION_SUMMARY.txt` checklist of what's submitted and what isn't.
- **Safe deletes:** removed files and deleted labs go to the **Recycle Bin**, not straight to oblivion.
- **Crash-safe data:** `labvault.json` is the database, and `labvault.json.bak` always holds the previous version.

## Install (one time)

Requires **Python 3** on Windows (with the `py` launcher).

```powershell
git clone https://github.com/vidalpradeep/lab-vault.git
cd lab-vault
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

This copies `labvault.py` to `%LOCALAPPDATA%\Programs\LabVault` and adds a **Lab Vault** shortcut to your Desktop and Start Menu. Your lab data is never touched by the installer.

To run it without installing:
```powershell
pyw labvault.py
```

## Using it on lab day

1. Click **+ New lab** (Ctrl+N) and fill in the course, lab title, date, and optionally the due date and Google Form link.
2. Click **Add files…** or **Add folder…** to copy your code in. Use **New text / code file** to paste code or write notes directly.
3. Write anything useful in **Notes**: outputs, viva questions, what went wrong.
4. After you submit the form, tick **I submitted this on Google Forms**.
5. Click **ZIP this lab** for a single ZIP, or **Back up everything (ZIP)** for every lab plus the submission checklist.

## Where your stuff lives

```
Documents\LabVault\
├── labvault.json          ← the app's database
├── labvault.json.bak      ← previous version (automatic backup)
├── _exports\              ← ZIPs are saved here by default
└── <Course>\
    └── <date> - <title>\
        ├── _labvault_info.txt   ← lab details, submission status, notes
        └── ...your files
```

Set the `LABVAULT_HOME` environment variable to keep the vault somewhere else (for example a synced folder).

## Keyboard shortcuts

| Key | Action |
| --- | --- |
| Ctrl+N | New lab |
| Ctrl+S | Save the lab (or the file in the editor) |
| Ctrl+F | Search |
| Del | Remove the selected file |
| F2 | Rename the selected file |
| Right-click | File menu |

## Tech
Python 3 · Tkinter/ttk · JSON storage · `zipfile` · Windows shell APIs via `ctypes` (Recycle Bin, Documents folder)

## License
[MIT](LICENSE)
