"""
Lab Vault - keep a proper copy of every lab.

- One entry per lab: course, title, date, due date, Google Form link, notes.
- "Submitted on Google Forms" checkbox you tick yourself (records when).
- Each lab gets its own real folder on disk (Documents\\LabVault\\<Course>\\<date> - <title>)
  holding copies of your code files, folders and text notes.
- Built-in text/code editor for quick notes or pasting code.
- ZIP a single lab, or back up everything into one ZIP (with a submission summary).

Run:  pyw labvault.py      (or double-click the shortcut made by install.ps1)
Data location can be overridden with the LABVAULT_HOME environment variable.
"""

import ctypes
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import uuid
import webbrowser
import zipfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

APP_NAME = "Lab Vault"
INFO_FILE = "_labvault_info.txt"
SKIP_DIRS = {"node_modules", "__pycache__", ".venv", "venv"}
TEXT_EXTS = {
    ".txt", ".md", ".py", ".c", ".cpp", ".cc", ".h", ".hpp", ".java", ".js", ".ts", ".jsx",
    ".tsx", ".html", ".htm", ".css", ".json", ".xml", ".csv", ".sql", ".sh", ".bat", ".ps1",
    ".yaml", ".yml", ".ini", ".cfg", ".toml", ".go", ".rs", ".kt", ".rb", ".php", ".cs",
    ".m", ".r", ".tex", ".log", ".asm", ".s", ".v", ".vhd", ".swift", ".dart", ".scala",
    ".lua", ".pl", ".gitignore", ".env", ".makefile", ".mk",
}
DATE_FMT = "%Y-%m-%d"


# ----------------------------------------------------------------------------- helpers

def documents_dir():
    """Real Documents folder (handles OneDrive redirection)."""
    try:
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:
            return buf.value
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Documents")


def default_home():
    return os.environ.get("LABVAULT_HOME") or os.path.join(documents_dir(), "LabVault")


def safe_name(s):
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", (s or "").strip())
    s = re.sub(r"\s+", " ", s).strip().rstrip(".")
    return s[:80]


def today():
    return dt.date.today().strftime(DATE_FMT)


def now_str():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M")


def valid_date(s, allow_blank=False):
    if not s:
        return allow_blank
    try:
        dt.datetime.strptime(s, DATE_FMT)
        return True
    except ValueError:
        return False


def human_size(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


def is_text_file(path):
    name = os.path.basename(path).lower()
    ext = os.path.splitext(name)[1]
    return ext in TEXT_EXTS or name in ("makefile", "dockerfile", "readme")


def unique_path(path):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while os.path.exists(f"{base} ({i}){ext}"):
        i += 1
    return f"{base} ({i}){ext}"


def recycle(path):
    """Send a file/folder to the Windows Recycle Bin. Returns True on success."""
    try:
        from ctypes import wintypes

        class SHFILEOPSTRUCTW(ctypes.Structure):
            _fields_ = [
                ("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT),
                ("pFrom", wintypes.LPCWSTR), ("pTo", wintypes.LPCWSTR),
                ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", wintypes.BOOL),
                ("hNameMappings", ctypes.c_void_p), ("lpszProgressTitle", wintypes.LPCWSTR),
            ]
        op = SHFILEOPSTRUCTW()
        op.wFunc = 3  # FO_DELETE
        op.pFrom = os.path.abspath(path) + "\0"
        op.fFlags = 0x40 | 0x10 | 0x4 | 0x400  # ALLOWUNDO | NOCONFIRMATION | SILENT | NOERRORUI
        return ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op)) == 0 and not os.path.exists(path)
    except Exception:
        return False


def remove_path(path, vault_root):
    """Recycle Bin first; fall back to a _trash folder inside the vault (never hard-deletes)."""
    if recycle(path):
        return "Recycle Bin"
    trash = os.path.join(vault_root, "_trash", dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
    os.makedirs(trash, exist_ok=True)
    shutil.move(path, unique_path(os.path.join(trash, os.path.basename(path))))
    return "LabVault\\_trash"


def show_in_explorer(path):
    if os.path.isfile(path):
        subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
    else:
        os.startfile(path)


# ----------------------------------------------------------------------------- data

class Vault:
    def __init__(self, root):
        self.root = os.path.abspath(root)
        os.makedirs(self.root, exist_ok=True)
        self.db_path = os.path.join(self.root, "labvault.json")
        self.exports = os.path.join(self.root, "_exports")
        self.labs = []
        self.load()

    # -- persistence
    def load(self):
        for p in (self.db_path, self.db_path + ".bak"):
            if os.path.exists(p):
                try:
                    with open(p, encoding="utf-8") as f:
                        self.labs = json.load(f).get("labs", [])
                    return
                except (ValueError, OSError):
                    continue
        self.labs = []

    def save(self):
        tmp = self.db_path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"version": 1, "labs": self.labs}, f, indent=2, ensure_ascii=False)
        if os.path.exists(self.db_path):
            shutil.copy2(self.db_path, self.db_path + ".bak")
        os.replace(tmp, self.db_path)

    # -- labs
    def get(self, lab_id):
        return next((l for l in self.labs if l["id"] == lab_id), None)

    def courses(self):
        return sorted({l["course"] for l in self.labs if l.get("course")}, key=str.lower)

    def lab_dir(self, lab):
        d = os.path.join(self.root, lab["folder"])
        os.makedirs(d, exist_ok=True)
        return d

    def desired_folder(self, lab, current=None):
        base = os.path.join(safe_name(lab["course"]) or "General",
                            safe_name(f'{lab["date"]} - {lab["title"]}') or "Untitled lab")
        cand, i = base, 2
        while os.path.exists(os.path.join(self.root, cand)) and \
                os.path.normcase(cand) != os.path.normcase(current or ""):
            cand, i = f"{base} ({i})", i + 1
        return cand

    def create_lab(self, course, title, date, due="", form_url=""):
        lab = {
            "id": uuid.uuid4().hex[:12], "course": course.strip(), "title": title.strip(),
            "date": date.strip(), "due": due.strip(), "form_url": form_url.strip(),
            "submitted": False, "submitted_at": None, "notes": "",
            "created": now_str(), "updated": now_str(),
        }
        lab["folder"] = self.desired_folder(lab)
        self.lab_dir(lab)
        self.labs.append(lab)
        self.write_info(lab)
        self.save()
        return lab

    def sync_folder(self, lab):
        """Rename the lab folder if course/title/date changed. Returns error text or None."""
        want = self.desired_folder(lab, current=lab["folder"])
        if want == lab["folder"]:
            return None
        old = os.path.join(self.root, lab["folder"])
        new = os.path.join(self.root, want)
        try:
            os.makedirs(os.path.dirname(new), exist_ok=True)
            if os.path.exists(old):
                os.rename(old, new)
            old_parent = os.path.dirname(old)
            lab["folder"] = want
            try:
                if old_parent != self.root and not os.listdir(old_parent):
                    os.rmdir(old_parent)
            except OSError:
                pass
        except OSError as e:
            return f"Couldn't rename the lab folder (is a file open?): {e.strerror}"
        return None

    def status(self, lab):
        if lab.get("submitted"):
            return "submitted"
        if lab.get("due") and valid_date(lab["due"]) and lab["due"] < today():
            return "overdue"
        return "pending"

    def info_text(self, lab):
        sub = f"YES  (ticked {lab['submitted_at']})" if lab.get("submitted") else "NO"
        return (
            f"Course:        {lab['course']}\n"
            f"Lab:           {lab['title']}\n"
            f"Lab date:      {lab['date']}\n"
            f"Due date:      {lab.get('due') or '-'}\n"
            f"Google Form:   {lab.get('form_url') or '-'}\n"
            f"Submitted:     {sub}\n"
            f"Last updated:  {lab.get('updated')}\n"
            f"\n------------------------------ Notes ------------------------------\n"
            f"{lab.get('notes') or ''}\n"
        )

    def write_info(self, lab):
        with open(os.path.join(self.lab_dir(lab), INFO_FILE), "w", encoding="utf-8") as f:
            f.write(self.info_text(lab))

    def summary_text(self):
        labs = sorted(self.labs, key=lambda l: (l.get("date") or "", l.get("course") or ""))
        done = sum(1 for l in labs if l.get("submitted"))
        lines = [
            "LAB VAULT - SUBMISSION SUMMARY",
            f"Generated: {now_str()}",
            f"Total labs: {len(labs)}   Submitted: {done}   Not submitted: {len(labs) - done}",
            "",
        ]
        for l in labs:
            mark = "[x]" if l.get("submitted") else ("[!]" if self.status(l) == "overdue" else "[ ]")
            extra = f"  submitted {l['submitted_at']}" if l.get("submitted") else \
                (f"  due {l['due']}" if l.get("due") else "")
            lines.append(f"{mark} {l.get('date', ''):10}  {l.get('course', ''):<14} {l.get('title', '')}{extra}")
        lines += ["", "[x] submitted   [ ] not submitted   [!] overdue"]
        return "\n".join(lines) + "\n"

    # -- files
    def copy_into(self, lab, paths, dest_rel="", ask_conflict=None):
        """Copy files/folders into the lab. Returns (copied_count, skipped_dir_names)."""
        dest_dir = os.path.join(self.lab_dir(lab), dest_rel)
        os.makedirs(dest_dir, exist_ok=True)
        copied, skipped = 0, set()

        def ignore(_d, names):
            hits = [n for n in names if n in SKIP_DIRS]
            skipped.update(hits)
            return hits

        for src in paths:
            src = os.path.abspath(src)
            if os.path.normcase(dest_dir).startswith(os.path.normcase(src)):
                continue  # can't copy a folder into itself
            target = os.path.join(dest_dir, os.path.basename(src.rstrip("\\/")))
            if os.path.exists(target):
                choice = ask_conflict(os.path.basename(target)) if ask_conflict else False
                if choice is None:
                    continue
                if choice:  # replace
                    if os.path.isdir(target) and not os.path.isdir(src):
                        continue
                else:
                    target = unique_path(target)
            if os.path.isdir(src):
                shutil.copytree(src, target, ignore=ignore, dirs_exist_ok=True)
            else:
                shutil.copy2(src, target)
            copied += 1
        return copied, sorted(skipped)

    def zip_lab(self, lab, zip_path):
        self.write_info(lab)
        d = self.lab_dir(lab)
        top = safe_name(f"{lab['course']} - {lab['date']} - {lab['title']}") or "lab"
        zabs = os.path.normcase(os.path.abspath(zip_path))
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
            for root, dirs, files in os.walk(d):
                for f in files:
                    full = os.path.join(root, f)
                    if os.path.normcase(os.path.abspath(full)) == zabs:
                        continue
                    z.write(full, os.path.join(top, os.path.relpath(full, d)))
        return zip_path

    def zip_everything(self, zip_path):
        for lab in self.labs:
            self.write_info(lab)
        self.save()
        skip = {os.path.normcase(self.exports), os.path.normcase(os.path.join(self.root, "_trash"))}
        zabs = os.path.normcase(os.path.abspath(zip_path))
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("LabVault/SUBMISSION_SUMMARY.txt", self.summary_text())
            for root, dirs, files in os.walk(self.root):
                dirs[:] = [x for x in dirs if os.path.normcase(os.path.join(root, x)) not in skip]
                for f in files:
                    full = os.path.join(root, f)
                    if f.endswith(".tmp") or os.path.normcase(os.path.abspath(full)) == zabs:
                        continue
                    z.write(full, os.path.join("LabVault", os.path.relpath(full, self.root)))
        return zip_path


# ----------------------------------------------------------------------------- editor

class Editor(tk.Toplevel):
    def __init__(self, app, path):
        super().__init__(app.root)
        self.app, self.path = app, path
        self.geometry("900x620")
        self.minsize(400, 250)

        bar = ttk.Frame(self, padding=(8, 6))
        bar.pack(fill="x")
        ttk.Button(bar, text="Save  (Ctrl+S)", command=self.save).pack(side="left")
        ttk.Button(bar, text="Paste clipboard", command=self.paste_all).pack(side="left", padx=6)
        self.wrap = tk.BooleanVar(value=False)
        ttk.Checkbutton(bar, text="Word wrap", variable=self.wrap, command=self.toggle_wrap).pack(side="left", padx=6)
        self.pos = ttk.Label(bar, text="", foreground="#666")
        self.pos.pack(side="right")

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)
        self.text = tk.Text(body, wrap="none", undo=True, font=("Consolas", 11), relief="flat",
                            padx=8, pady=6, borderwidth=0, background="#fdfdfd")
        ys = ttk.Scrollbar(body, orient="vertical", command=self.text.yview)
        xs = ttk.Scrollbar(body, orient="horizontal", command=self.text.xview)
        self.text.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self.text.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)

        content = ""
        if os.path.exists(path):
            raw = open(path, "rb").read()
            for enc in ("utf-8-sig", "cp1252", "latin-1"):
                try:
                    content = raw.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
        self.text.insert("1.0", content.replace("\r\n", "\n"))
        self.text.edit_reset()
        self.text.edit_modified(False)

        self.text.bind("<Tab>", lambda e: (self.text.insert("insert", "    "), "break")[1])
        self.text.bind("<<Modified>>", lambda e: self.update_title())
        self.text.bind("<KeyRelease>", lambda e: self.update_pos())
        self.text.bind("<ButtonRelease>", lambda e: self.update_pos())
        self.bind("<Control-s>", lambda e: (self.save(), "break")[1])
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.update_title()
        self.update_pos()
        self.text.focus_set()
        app.editors.append(self)

    def modified(self):
        return bool(self.text.edit_modified())

    def update_title(self):
        self.title(("* " if self.modified() else "") + os.path.basename(self.path) + f" - {APP_NAME}")

    def update_pos(self):
        line, col = self.text.index("insert").split(".")
        self.pos.config(text=f"Ln {line}, Col {int(col) + 1}")

    def toggle_wrap(self):
        self.text.configure(wrap="word" if self.wrap.get() else "none")

    def paste_all(self):
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            return
        self.text.insert("insert", clip)

    def save(self):
        data = self.text.get("1.0", "end-1c")
        with open(self.path, "w", encoding="utf-8", newline="") as f:
            f.write(data)
        self.text.edit_modified(False)
        self.update_title()
        self.app.refresh_files()
        self.app.set_status(f"Saved {os.path.basename(self.path)}")

    def close(self, force=False):
        if self.modified() and not force:
            ans = messagebox.askyesnocancel(APP_NAME, f"Save changes to {os.path.basename(self.path)}?", parent=self)
            if ans is None:
                return False
            if ans:
                self.save()
        if self in self.app.editors:
            self.app.editors.remove(self)
        self.destroy()
        return True


# ----------------------------------------------------------------------------- new lab dialog

class NewLabDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app, self.result = app, None
        self.title("New lab")
        self.transient(app.root)
        self.resizable(False, False)
        f = ttk.Frame(self, padding=16)
        f.pack(fill="both", expand=True)

        self.course = tk.StringVar(value=app.last_course)
        self.title_v = tk.StringVar()
        self.date = tk.StringVar(value=today())
        self.due = tk.StringVar()
        self.url = tk.StringVar()

        rows = [
            ("Course / subject", ttk.Combobox(f, textvariable=self.course, values=app.vault.courses(), width=40)),
            ("Lab title", ttk.Entry(f, textvariable=self.title_v, width=42)),
            ("Lab date (YYYY-MM-DD)", ttk.Entry(f, textvariable=self.date, width=42)),
            ("Due date (optional)", ttk.Entry(f, textvariable=self.due, width=42)),
            ("Google Form link (optional)", ttk.Entry(f, textvariable=self.url, width=42)),
        ]
        for i, (label, w) in enumerate(rows):
            ttk.Label(f, text=label).grid(row=i, column=0, sticky="w", pady=4, padx=(0, 10))
            w.grid(row=i, column=1, sticky="ew", pady=4)
        btns = ttk.Frame(f)
        btns.grid(row=len(rows), column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(btns, text="Create lab", command=self.ok, style="Accent.TButton").pack(side="right", padx=6)
        self.bind("<Return>", lambda e: self.ok())
        self.bind("<Escape>", lambda e: self.destroy())
        (rows[1][1] if self.course.get() else rows[0][1]).focus_set()
        self.update_idletasks()
        x = app.root.winfo_rootx() + (app.root.winfo_width() - self.winfo_width()) // 2
        y = app.root.winfo_rooty() + 80
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()

    def ok(self):
        if not self.course.get().strip() or not self.title_v.get().strip():
            messagebox.showwarning("New lab", "Please fill in the course and the lab title.", parent=self)
            return
        if not valid_date(self.date.get().strip()) or not valid_date(self.due.get().strip(), allow_blank=True):
            messagebox.showwarning("New lab", "Dates must look like 2026-11-28.", parent=self)
            return
        self.result = (self.course.get(), self.title_v.get(), self.date.get(), self.due.get(), self.url.get())
        self.destroy()


# ----------------------------------------------------------------------------- main app

class App:
    def __init__(self, root, vault):
        self.root, self.vault = root, vault
        self.current_id = None
        self.dirty = False
        self.loading = False
        self.editors = []
        self.last_course = ""

        root.title(APP_NAME)
        self.scale = root.winfo_fpixels("1i") / 96.0
        root.geometry(f"{int(1200 * self.scale)}x{int(720 * self.scale)}")
        root.minsize(int(900 * self.scale), int(560 * self.scale))
        try:
            root.state("zoomed")  # start maximized
        except tk.TclError:
            pass
        self.setup_style()
        self.build_ui()
        # keep the lab list at ~38% of the width until the user drags the divider
        self._sash_user = False

        def place_sash():
            w = self.pane.winfo_width()
            if not self._sash_user and w > 1:
                self.pane.sashpos(0, max(int(w * 0.38), min(int(480 * self.scale), w // 2)))
        self.pane.bind("<ButtonPress-1>", lambda e: setattr(self, "_sash_user", True))
        self.pane.bind("<Configure>", lambda e: root.after_idle(place_sash))
        self.refresh_list()
        self.show_detail(False)
        kids = self.labs_tv.get_children()
        if kids:
            self.labs_tv.selection_set(kids[0])
            self.labs_tv.focus(kids[0])
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.bind("<Control-n>", lambda e: self.new_lab())
        root.bind("<Control-s>", lambda e: self.save_current(explicit=True))
        root.bind("<Control-f>", lambda e: self.search_entry.focus_set())

    # -- style
    def setup_style(self):
        s = ttk.Style(self.root)
        self.root.option_add("*Font", ("Segoe UI", 10))
        s.configure(".", font=("Segoe UI", 10))
        s.configure("Treeview", rowheight=int(26 * self.scale))
        s.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        s.configure("Header.TLabel", font=("Segoe UI", 15, "bold"))
        s.configure("Muted.TLabel", foreground="#666")
        s.configure("Big.TCheckbutton", font=("Segoe UI", 12, "bold"))
        s.configure("Accent.TButton", font=("Segoe UI", 10, "bold"))
        s.configure("Status.TLabel", foreground="#444", padding=(10, 4))

    # -- layout
    def build_ui(self):
        top = ttk.Frame(self.root, padding=(10, 8))
        top.pack(fill="x")
        ttk.Button(top, text="+ New lab", command=self.new_lab, style="Accent.TButton").pack(side="left")
        ttk.Button(top, text="Delete lab", command=self.delete_lab).pack(side="left", padx=(6, 0))
        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=10)
        ttk.Button(top, text="ZIP this lab", command=self.zip_lab).pack(side="left")
        ttk.Button(top, text="Back up everything (ZIP)", command=self.zip_all).pack(side="left", padx=(6, 0))
        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=10)
        ttk.Button(top, text="Open vault folder", command=lambda: os.startfile(self.vault.root)).pack(side="left")

        self.status = ttk.Label(self.root, text="", style="Status.TLabel", anchor="w")
        self.status.pack(fill="x", side="bottom")

        pane = self.pane = ttk.PanedWindow(self.root, orient="horizontal")
        pane.pack(fill="both", expand=True, padx=10)

        # left: search/filter + lab list
        left = ttk.Frame(pane)
        sf = ttk.Frame(left, padding=(0, 0, 0, 6))
        sf.pack(fill="x")
        ttk.Label(sf, text="Search").pack(side="left", padx=(0, 4))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self.refresh_list())
        self.search_entry = ttk.Entry(sf, textvariable=self.search_var)
        self.search_entry.pack(side="left", fill="x", expand=True)
        self.filter_var = tk.StringVar(value="All")
        cb = ttk.Combobox(sf, textvariable=self.filter_var, state="readonly", width=13,
                          values=["All", "Not submitted", "Overdue", "Submitted"])
        cb.pack(side="left", padx=(6, 0))
        cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        lf = ttk.Frame(left)
        lf.pack(fill="both", expand=True)
        cols = ("status", "date", "course", "title")
        self.labs_tv = ttk.Treeview(lf, columns=cols, show="headings", selectmode="browse")
        for c, w, label in (("status", 115, "Google Form"), ("date", 100, "Date"),
                            ("course", 100, "Course"), ("title", 180, "Lab")):
            self.labs_tv.heading(c, text=label)
            self.labs_tv.column(c, width=int(w * self.scale), minwidth=int(60 * self.scale),
                                stretch=(c == "title"))
        self.labs_tv.tag_configure("submitted", foreground="#1a7f37")
        self.labs_tv.tag_configure("pending", foreground="#9a6700")
        self.labs_tv.tag_configure("overdue", foreground="#c62828")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.labs_tv.yview)
        self.labs_tv.configure(yscrollcommand=sb.set)
        self.labs_tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.labs_tv.bind("<<TreeviewSelect>>", self.on_select)
        self.labs_tv.bind("<Delete>", lambda e: self.delete_lab())
        pane.add(left, weight=2)

        # right: details
        self.right = ttk.Frame(pane, padding=(14, 0, 0, 0))
        pane.add(self.right, weight=3)

        self.empty = ttk.Frame(self.right)
        ttk.Label(self.empty, text="No lab selected", font=("Segoe UI", 15, "bold")).pack(pady=(80, 6))
        ttk.Label(self.empty, text="Click  “+ New lab”  (Ctrl+N) to start keeping a copy of your lab work.",
                  style="Muted.TLabel").pack()

        d = self.detail = ttk.Frame(self.right)
        self.header = ttk.Label(d, text="", font=("Segoe UI", 15, "bold"))
        self.header.grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))

        self.v_course, self.v_title = tk.StringVar(), tk.StringVar()
        self.v_date, self.v_due, self.v_url = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.v_sub = tk.BooleanVar()
        for v in (self.v_course, self.v_title, self.v_date, self.v_due, self.v_url):
            v.trace_add("write", self.mark_dirty)

        ttk.Label(d, text="Course").grid(row=1, column=0, sticky="w")
        self.course_cb = ttk.Combobox(d, textvariable=self.v_course)
        self.course_cb.grid(row=1, column=1, sticky="ew", padx=(6, 14), pady=3)
        ttk.Label(d, text="Lab title").grid(row=1, column=2, sticky="w")
        ttk.Entry(d, textvariable=self.v_title).grid(row=1, column=3, sticky="ew", padx=(6, 0), pady=3)
        ttk.Label(d, text="Lab date").grid(row=2, column=0, sticky="w")
        ttk.Entry(d, textvariable=self.v_date).grid(row=2, column=1, sticky="ew", padx=(6, 14), pady=3)
        ttk.Label(d, text="Due date").grid(row=2, column=2, sticky="w")
        ttk.Entry(d, textvariable=self.v_due).grid(row=2, column=3, sticky="ew", padx=(6, 0), pady=3)
        ttk.Label(d, text="Google Form").grid(row=3, column=0, sticky="w")
        urlrow = ttk.Frame(d)
        urlrow.grid(row=3, column=1, columnspan=3, sticky="ew", padx=(6, 0), pady=3)
        ttk.Entry(urlrow, textvariable=self.v_url).pack(side="left", fill="x", expand=True)
        ttk.Button(urlrow, text="Open form ↗", command=self.open_form).pack(side="left", padx=(6, 0))
        d.columnconfigure(1, weight=1)
        d.columnconfigure(3, weight=2)

        subrow = ttk.Frame(d, padding=(0, 10, 0, 6))
        subrow.grid(row=4, column=0, columnspan=4, sticky="ew")
        ttk.Checkbutton(subrow, text="  I submitted this on Google Forms", variable=self.v_sub,
                        command=self.toggle_submitted, style="Big.TCheckbutton").pack(side="left")
        self.sub_label = ttk.Label(subrow, text="", style="Muted.TLabel")
        self.sub_label.pack(side="left", padx=12)

        nf = ttk.LabelFrame(d, text=" Notes (what you did, outputs, viva questions, anything) ", padding=6)
        nf.grid(row=5, column=0, columnspan=4, sticky="nsew", pady=(4, 6))
        self.notes = tk.Text(nf, height=4, wrap="word", undo=True, font=("Segoe UI", 10),
                             relief="flat", borderwidth=0, padx=6, pady=4)
        nsb = ttk.Scrollbar(nf, orient="vertical", command=self.notes.yview)
        self.notes.configure(yscrollcommand=nsb.set)
        self.notes.pack(side="left", fill="both", expand=True)
        nsb.pack(side="left", fill="y")
        self.notes.bind("<<Modified>>", self.on_notes_modified)

        ff = ttk.LabelFrame(d, text=" Files in this lab (copies stored in the vault) ", padding=6)
        ff.grid(row=6, column=0, columnspan=4, sticky="nsew")
        d.rowconfigure(5, weight=1)
        d.rowconfigure(6, weight=3)

        fb = ttk.Frame(ff, padding=(0, 0, 0, 6))
        fb.pack(fill="x")
        for text, cmd in (("Add files…", self.add_files), ("Add folder…", self.add_folder),
                          ("New text / code file", self.new_text_file)):
            ttk.Button(fb, text=text, command=cmd).pack(side="left", padx=(0, 4))
        for text, cmd in (("Remove", self.remove_files), ("Rename…", self.rename_file),
                          ("Show in Explorer", self.reveal_file), ("Open", self.open_file)):
            ttk.Button(fb, text=text, command=cmd).pack(side="right", padx=(4, 0))

        fl = ttk.Frame(ff)
        fl.pack(fill="both", expand=True)
        self.files_tv = ttk.Treeview(fl, columns=("size", "modified"), show="tree headings", selectmode="extended")
        self.files_tv.heading("#0", text="Name", anchor="w")
        self.files_tv.heading("size", text="Size", anchor="e")
        self.files_tv.heading("modified", text="Modified", anchor="w")
        self.files_tv.column("#0", width=int(280 * self.scale))
        self.files_tv.column("size", width=int(80 * self.scale), anchor="e", stretch=False)
        self.files_tv.column("modified", width=int(140 * self.scale), stretch=False)
        fsb = ttk.Scrollbar(fl, orient="vertical", command=self.files_tv.yview)
        self.files_tv.configure(yscrollcommand=fsb.set)
        self.files_tv.pack(side="left", fill="both", expand=True)
        fsb.pack(side="left", fill="y")
        self.files_tv.bind("<Double-1>", lambda e: self.open_file())
        self.files_tv.bind("<Return>", lambda e: self.open_file())
        self.files_tv.bind("<Delete>", lambda e: self.remove_files())
        self.files_tv.bind("<F2>", lambda e: self.rename_file())

        menu = self.files_menu = tk.Menu(self.root, tearoff=0)
        for text, cmd in (("Open", self.open_file), ("Open with default app", self.open_default),
                          ("Show in Explorer", self.reveal_file), (None, None),
                          ("Rename…  (F2)", self.rename_file), ("Remove  (Del)", self.remove_files),
                          (None, None), ("Add files…", self.add_files), ("Add folder…", self.add_folder),
                          ("New text / code file", self.new_text_file)):
            if text is None:
                menu.add_separator()
            else:
                menu.add_command(label=text, command=cmd)

        def popup(e):
            row = self.files_tv.identify_row(e.y)
            if row and row not in self.files_tv.selection():
                self.files_tv.selection_set(row)
            menu.tk_popup(e.x_root, e.y_root)
        self.files_tv.bind("<Button-3>", popup)

        bottom = ttk.Frame(d, padding=(0, 8, 0, 0))
        bottom.grid(row=7, column=0, columnspan=4, sticky="ew")
        self.folder_label = ttk.Label(bottom, text="", style="Muted.TLabel", cursor="hand2")
        self.folder_label.pack(side="left")
        self.folder_label.bind("<Button-1>", lambda e: self.current() and os.startfile(self.vault.lab_dir(self.current())))
        ttk.Button(bottom, text="Save  (Ctrl+S)", command=lambda: self.save_current(explicit=True),
                   style="Accent.TButton").pack(side="right")

    # -- helpers
    def current(self):
        return self.vault.get(self.current_id) if self.current_id else None

    def set_status(self, msg=None):
        labs = self.vault.labs
        done = sum(1 for l in labs if l.get("submitted"))
        over = sum(1 for l in labs if self.vault.status(l) == "overdue")
        base = f"{len(labs)} labs  ·  {done} submitted  ·  {len(labs) - done} not submitted"
        if over:
            base += f"  ·  ⚠ {over} overdue"
        base += f"      Vault: {self.vault.root}"
        self.status.config(text=(msg + "      |      " + base) if msg else base)

    def show_detail(self, on):
        if on:
            self.empty.pack_forget()
            self.detail.pack(fill="both", expand=True)
        else:
            self.detail.pack_forget()
            self.empty.pack(fill="both", expand=True)

    def mark_dirty(self, *_):
        if not self.loading:
            self.dirty = True

    def on_notes_modified(self, _e=None):
        if self.notes.edit_modified():
            self.mark_dirty()
            self.notes.edit_modified(False)

    # -- list
    def refresh_list(self):
        q = self.search_var.get().strip().lower() if hasattr(self, "search_var") else ""
        flt = self.filter_var.get() if hasattr(self, "filter_var") else "All"
        self.loading = True
        try:
            self.labs_tv.delete(*self.labs_tv.get_children())
            labs = sorted(self.vault.labs, key=lambda l: (l.get("date") or "", l.get("created") or ""), reverse=True)
            for lab in labs:
                st = self.vault.status(lab)
                if flt == "Submitted" and st != "submitted":
                    continue
                if flt == "Not submitted" and st == "submitted":
                    continue
                if flt == "Overdue" and st != "overdue":
                    continue
                hay = " ".join([lab.get("course", ""), lab.get("title", ""), lab.get("notes", ""), lab.get("date", "")]).lower()
                if q and q not in hay:
                    continue
                label = {"submitted": "✔ Submitted", "pending": "○ Not yet", "overdue": "⚠ Overdue"}[st]
                self.labs_tv.insert("", "end", iid=lab["id"], tags=(st,),
                                    values=(label, lab.get("date", ""), lab.get("course", ""), lab.get("title", "")))
            if self.current_id and self.labs_tv.exists(self.current_id):
                self.labs_tv.selection_set(self.current_id)
                self.labs_tv.see(self.current_id)
        finally:
            self.loading = False
        self.set_status()

    def on_select(self, _e=None):
        if self.loading:
            return
        sel = self.labs_tv.selection()
        new_id = sel[0] if sel else None
        if new_id == self.current_id:
            return
        if self.dirty:
            self.save_current()
        self.load_lab(new_id)

    def load_lab(self, lab_id):
        self.current_id = lab_id
        lab = self.current()
        if not lab:
            self.show_detail(False)
            return
        self.loading = True
        try:
            self.course_cb.configure(values=self.vault.courses())
            self.v_course.set(lab.get("course", ""))
            self.v_title.set(lab.get("title", ""))
            self.v_date.set(lab.get("date", ""))
            self.v_due.set(lab.get("due", ""))
            self.v_url.set(lab.get("form_url", ""))
            self.v_sub.set(bool(lab.get("submitted")))
            self.notes.delete("1.0", "end")
            self.notes.insert("1.0", lab.get("notes", ""))
            self.notes.edit_reset()
            self.notes.edit_modified(False)
        finally:
            self.loading = False
        self.dirty = False
        self.update_header()
        self.refresh_files()
        self.show_detail(True)

    def update_header(self):
        lab = self.current()
        if not lab:
            return
        self.header.config(text=f"{lab['course']}  ·  {lab['title']}")
        if lab.get("submitted"):
            self.sub_label.config(text=f"✔ Ticked on {lab.get('submitted_at')}", foreground="#1a7f37")
        elif self.vault.status(lab) == "overdue":
            self.sub_label.config(text=f"⚠ Not submitted — was due {lab['due']}", foreground="#c62828")
        else:
            self.sub_label.config(text="Not submitted yet" + (f" — due {lab['due']}" if lab.get("due") else ""),
                                  foreground="#9a6700")
        self.folder_label.config(text="📂 " + os.path.join(self.vault.root, lab["folder"]))

    # -- saving
    def save_current(self, explicit=False):
        lab = self.current()
        if not lab:
            return True
        lab["course"] = self.v_course.get().strip() or "General"
        lab["title"] = self.v_title.get().strip() or "Untitled lab"
        lab["date"] = self.v_date.get().strip()
        lab["due"] = self.v_due.get().strip()
        lab["form_url"] = self.v_url.get().strip()
        lab["notes"] = self.notes.get("1.0", "end-1c")
        lab["updated"] = now_str()
        warn = None
        if not valid_date(lab["date"]) or not valid_date(lab["due"], allow_blank=True):
            warn = "Dates should look like 2026-11-28."
        err = self.vault.sync_folder(lab)
        try:
            self.vault.write_info(lab)
            self.vault.save()
        except OSError as e:
            messagebox.showerror(APP_NAME, f"Couldn't save: {e}")
            return False
        self.dirty = False
        self.last_course = lab["course"]
        self.refresh_list()
        self.update_header()
        if explicit:
            self.refresh_files()
        self.set_status(err or warn or f"Saved “{lab['title']}”")
        return True

    def toggle_submitted(self):
        lab = self.current()
        if not lab:
            return
        lab["submitted"] = bool(self.v_sub.get())
        lab["submitted_at"] = now_str() if lab["submitted"] else None
        self.save_current()
        self.set_status("Marked as submitted ✔" if lab["submitted"] else "Marked as NOT submitted")

    # -- lab actions
    def new_lab(self):
        if self.dirty:
            self.save_current()
        dlg = NewLabDialog(self)
        self.root.wait_window(dlg)
        if not dlg.result:
            return
        lab = self.vault.create_lab(*dlg.result)
        self.last_course = lab["course"]
        self.search_var.set("")
        self.filter_var.set("All")
        self.current_id = None
        self.refresh_list()
        self.labs_tv.selection_set(lab["id"])
        self.labs_tv.see(lab["id"])
        self.set_status(f"Created “{lab['title']}” — now add your files")

    def delete_lab(self):
        lab = self.current()
        if not lab:
            return
        if not messagebox.askyesno(APP_NAME, f"Delete the lab “{lab['title']}” ({lab['course']})?\n\n"
                                             "Its folder and files go to the Recycle Bin, so you can still restore them.",
                                   icon="warning"):
            return
        d = os.path.join(self.vault.root, lab["folder"])
        where = ""
        if os.path.exists(d):
            try:
                where = remove_path(d, self.vault.root)
            except OSError as e:
                messagebox.showerror(APP_NAME, f"Couldn't remove the folder (is a file open?)\n{e}")
                return
            parent = os.path.dirname(d)
            try:
                if parent != self.vault.root and not os.listdir(parent):
                    os.rmdir(parent)
            except OSError:
                pass
        self.vault.labs = [l for l in self.vault.labs if l["id"] != lab["id"]]
        self.vault.save()
        self.current_id, self.dirty = None, False
        self.refresh_list()
        kids = self.labs_tv.get_children()
        if kids:
            self.labs_tv.selection_set(kids[0])
        else:
            self.show_detail(False)
        self.set_status(f"Deleted “{lab['title']}”" + (f" (files moved to {where})" if where else ""))

    def open_form(self):
        url = self.v_url.get().strip()
        if not url:
            messagebox.showinfo(APP_NAME, "Paste the Google Form link into the box first.")
            return
        if not re.match(r"^https?://", url, re.I):
            url = "https://" + url
        webbrowser.open(url)

    def ask_save_zip(self, name):
        os.makedirs(self.vault.exports, exist_ok=True)
        return filedialog.asksaveasfilename(
            title="Save ZIP as", initialdir=self.vault.exports, initialfile=name,
            defaultextension=".zip", filetypes=[("ZIP archive", "*.zip")])

    def after_zip(self, path):
        self.set_status(f"ZIP saved: {path}")
        if messagebox.askyesno(APP_NAME, f"ZIP created:\n{path}\n\nShow it in Explorer?"):
            show_in_explorer(path)

    def zip_lab(self):
        lab = self.current()
        if not lab:
            messagebox.showinfo(APP_NAME, "Select a lab first.")
            return
        self.save_current()
        path = self.ask_save_zip(safe_name(f"{lab['course']} - {lab['date']} - {lab['title']}") + ".zip")
        if path:
            self.vault.zip_lab(lab, path)
            self.after_zip(path)

    def zip_all(self):
        if self.dirty:
            self.save_current()
        path = self.ask_save_zip(f"LabVault-backup-{dt.datetime.now():%Y%m%d-%H%M}.zip")
        if path:
            self.root.config(cursor="watch")
            self.root.update()
            try:
                self.vault.zip_everything(path)
            finally:
                self.root.config(cursor="")
            self.after_zip(path)

    # -- files
    def refresh_files(self):
        tv = self.files_tv
        lab = self.current()
        opened = {i for i in self._all_items() if tv.item(i, "open")}
        tv.delete(*tv.get_children())
        if not lab:
            return
        root_dir = self.vault.lab_dir(lab)

        def add(parent, path, rel):
            try:
                entries = sorted(os.scandir(path), key=lambda e: (not e.is_dir(), e.name.lower()))
            except OSError:
                return
            for e in entries:
                if e.name.startswith("_labvault"):
                    continue
                r = os.path.join(rel, e.name) if rel else e.name
                if e.is_dir():
                    node = tv.insert(parent, "end", iid=r, text="📁 " + e.name, values=("", ""), open=r in opened)
                    add(node, e.path, r)
                else:
                    st = e.stat()
                    icon = "📝 " if is_text_file(e.name) else "📄 "
                    tv.insert(parent, "end", iid=r, text=icon + e.name,
                              values=(human_size(st.st_size), dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")))
        add("", root_dir, "")
        if not tv.get_children():
            tv.insert("", "end", iid="__empty__", text="(empty — use “Add files…”, “Add folder…” or “New text / code file”)")

    def _all_items(self, parent=""):
        out = []
        for i in self.files_tv.get_children(parent):
            out.append(i)
            out.extend(self._all_items(i))
        return out

    def selected_paths(self):
        lab = self.current()
        if not lab:
            return []
        base = self.vault.lab_dir(lab)
        return [os.path.join(base, i) for i in self.files_tv.selection() if i != "__empty__"]

    def target_rel_dir(self):
        """If a folder is selected, add into it; otherwise lab root."""
        lab = self.current()
        for i in self.files_tv.selection():
            if i != "__empty__" and os.path.isdir(os.path.join(self.vault.lab_dir(lab), i)):
                return i
        return ""

    def ask_conflict(self, name):
        return messagebox.askyesnocancel(
            APP_NAME, f"“{name}” is already in this lab.\n\nYes = replace it\nNo = keep both (adds a number)\nCancel = skip")

    def _copy(self, paths):
        lab = self.current()
        if not lab or not paths:
            return
        try:
            n, skipped = self.vault.copy_into(lab, paths, self.target_rel_dir(), self.ask_conflict)
        except (OSError, shutil.Error) as e:
            messagebox.showerror(APP_NAME, f"Copy failed:\n{e}")
            self.refresh_files()
            return
        lab["updated"] = now_str()
        self.vault.save()
        self.refresh_files()
        msg = f"Copied {n} item(s) into the vault"
        if skipped:
            msg += f" (skipped {', '.join(skipped)})"
        self.set_status(msg)

    def add_files(self):
        if self.current():
            self._copy(list(filedialog.askopenfilenames(title="Add files to this lab")))

    def add_folder(self):
        if self.current():
            d = filedialog.askdirectory(title="Add a folder (e.g. your project) to this lab", mustexist=True)
            if d:
                self._copy([d])

    def new_text_file(self):
        lab = self.current()
        if not lab:
            return
        name = simpledialog.askstring(APP_NAME, "File name (e.g. program.py, output.txt, viva-notes.md):",
                                      initialvalue="notes.txt", parent=self.root)
        if not name:
            return
        name = safe_name(name)
        if not os.path.splitext(name)[1]:
            name += ".txt"
        path = os.path.join(self.vault.lab_dir(lab), self.target_rel_dir(), name)
        if os.path.exists(path):
            if not messagebox.askyesno(APP_NAME, f"“{name}” already exists. Open it?"):
                return
        else:
            open(path, "w", encoding="utf-8").close()
        self.refresh_files()
        Editor(self, path)

    def open_file(self):
        for p in self.selected_paths()[:5]:
            if os.path.isdir(p):
                continue
            if is_text_file(p):
                existing = next((e for e in self.editors if os.path.normcase(e.path) == os.path.normcase(p)), None)
                if existing:
                    existing.lift()
                    existing.focus_force()
                else:
                    Editor(self, p)
            else:
                os.startfile(p)

    def open_default(self):
        for p in self.selected_paths()[:5]:
            os.startfile(p)

    def reveal_file(self):
        paths = self.selected_paths()
        if paths:
            show_in_explorer(paths[0])
        elif self.current():
            os.startfile(self.vault.lab_dir(self.current()))

    def rename_file(self):
        paths = self.selected_paths()
        if len(paths) != 1:
            messagebox.showinfo(APP_NAME, "Select one file or folder to rename.")
            return
        p = paths[0]
        new = simpledialog.askstring(APP_NAME, "New name:", initialvalue=os.path.basename(p), parent=self.root)
        if not new or safe_name(new) == os.path.basename(p):
            return
        target = os.path.join(os.path.dirname(p), safe_name(new))
        if os.path.exists(target):
            messagebox.showwarning(APP_NAME, "Something with that name already exists.")
            return
        try:
            os.rename(p, target)
        except OSError as e:
            messagebox.showerror(APP_NAME, f"Rename failed:\n{e}")
        for ed in self.editors:
            if os.path.normcase(ed.path) == os.path.normcase(p):
                ed.path = target
                ed.update_title()
        self.refresh_files()

    def remove_files(self):
        paths = self.selected_paths()
        if not paths:
            return
        names = "\n".join("• " + os.path.basename(p) for p in paths[:10]) + ("\n…" if len(paths) > 10 else "")
        if not messagebox.askyesno(APP_NAME, f"Remove these from the lab?\n\n{names}\n\nThey go to the Recycle Bin.",
                                   icon="warning"):
            return
        for p in paths:
            if os.path.exists(p):
                try:
                    remove_path(p, self.vault.root)
                except OSError as e:
                    messagebox.showerror(APP_NAME, f"Couldn't remove {os.path.basename(p)}:\n{e}")
        self.refresh_files()
        self.set_status(f"Removed {len(paths)} item(s)")

    # -- close
    def on_close(self):
        for ed in list(self.editors):
            if not ed.close():
                return
        if self.dirty:
            self.save_current()
        self.root.destroy()


def main():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    try:
        vault = Vault(default_home())
    except OSError as e:
        messagebox.showerror(APP_NAME, f"Can't open the vault folder:\n{e}")
        return
    App(root, vault)
    root.mainloop()


if __name__ == "__main__":
    main()
