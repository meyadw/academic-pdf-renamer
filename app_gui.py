"""Window for Academic PDF Renamer (tkinter, ships with Python on Windows)."""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import webbrowser
from collections import Counter

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pdf_renamer as R

# --------------------------------------------------------------------------------------
# Help texts
# --------------------------------------------------------------------------------------
HELP = {
    "Quick guide": f"""Academic PDF Renamer {R.__version__}

1.  Press Browse… and choose a folder.
    The PDFs are read straight away and the table fills with suggested names.

2.  Check the table.
    • Yellow rows = the app is not sure. Look at these first
      (tick "Show only rows to check" to see just them).
    • Double-click a new name to change it.
    • Double-click the Type to choose another folder type.
    • Select rows and press Space to skip them (✔ disappears).
    • Right-click a row to open the PDF.

3.  Press 2. Rename.  Nothing changes before this.

4.  Changed your mind?  Press Undo last run.

Tip: tick "Sort into type folders" to get folders such as
Research Articles, Reviews, Standard Methods, Books & Chapters, Theses …

You can open this guide any time from Help ▸ Quick guide (F1).""",

    "How names are built": """Research papers, reviews, theses, books
    FirstAuthor Year - Title.pdf
    e.g.  Bochner 2001 - Phenotype MicroArrays for High-Throughput Phenotypic Testing.pdf
    No author found:  Year - Title.pdf
    No year found:    Author n.d. - Title.pdf

Standard methods (number, year, then title)
    BS ISO 16000-20-2014 - Indoor air - Part 20 Detection and counting of moulds.pdf
    ASTM D5464-2016 - Standard Test Method for pH Measurement of Water.pdf   (ASTM "-16" → 2016)
    AOAC 2011.03 - Detection of Listeria monocytogenes in Foods.pdf           (year is in the number)
    APHA SM 9223 B-2016 - Enzyme Substrate Coliform Test.pdf
    GSO ISO 4833-1-2013 - …    KWS 1234-2019 - …    EPA Method 1623.1 - …

Patents
    US 1234567 B2 Title … (inventor and year)

ZIP files
    One PDF inside      → the ZIP gets the paper's name.
    Several PDFs inside → unpacked into a folder named after the ZIP, and each PDF is renamed.
                          The original ZIP is kept, or sent to the Recycle Bin if you choose so.

Always
    • Characters Windows does not allow ( : / ? * " < > | ) are removed.
    • Full paths stay under the Windows 260-character limit (long titles are shortened).
    • An existing file is never overwritten: a second file gets " (2)".
    • Arabic notes you typed in the old name (e.g. هام, فكرة) stay at the end.""",

    "What the options do": """Include subfolders          Also read the folders inside the chosen folder.
Include ZIP files           Look inside ZIP files for PDFs (see "How names are built").
Sort into type folders      Move each file into a folder for its type, inside the folder where it is:
                            Research Articles · Reviews · Standard Methods · Books & Chapters ·
                            Theses · Patents · Product Sheets & Manuals · Unsorted
                            (Unsorted = the app could not tell; files without a title go here too.)
Move exact duplicates       Files with exactly the same content (byte for byte) are found even when
                            their names differ. One copy is kept; the others go to a _Duplicates
                            folder in the chosen folder. Nothing is deleted.
Check online (Crossref)     Needs internet. Confirms title, first author, year and journal from
                            Crossref, by DOI or, if there is no DOI, by searching the title.
                            Slower, but more accurate. Your PDFs are not uploaded: only the title
                            or DOI is sent.
Keep Arabic notes           Keeps words like هام or فكرة from the old name at the end of the new one.
Redo already-renamed files  Normally files that already look like "Author Year - Title" are left
                            alone. Tick this to read them again.
After unpacking a ZIP       Keep the original ZIP, or send it to the Recycle Bin (you can restore it
                            from there).
Extra standard bodies       Add your own standard organisations, separated by commas,
                            e.g.  KS, CODEX, OIV   (see Help ▸ Standard bodies).
Show only rows to check     Hides the rows the app is sure about.""",

    "Standard bodies": """Recognised without any setting:
    ISO, IEC, ISO/IEC, BS, EN, BS EN, BS EN ISO, DIN, NF, UNE, UNI, CEN, PD, DD,
    ASTM, AOAC, APHA (Standard Methods / SM), US EPA Methods,
    GSO (Gulf), SASO (Saudi), KWS (Kuwait), QS, UAE.S, OS,
    AS, NZS, AS/NZS, JIS, GB, CSA, ANSI, IS, SANS, SS, CLSI, NMKL, ASHRAE, API, IP
    and combinations such as "GSO ISO 4833-1:2013" or "DIN EN ISO 6579-1".

Your own: type them in "Extra standard bodies", separated by commas,
for example   KS, CODEX, OIV, ICUMSA
They are then recognised the same way, e.g. "KS 1234:2019" → KS 1234-2019 - Title.

How a standard is recognised
    The number must be on the first page together with words such as
    "International Standard", "Standard Test Method", "Official Method",
    "Designation:", "ICS", "edition" … or in the file name.
    A research paper that only cites ISO 6579 stays a research paper.""",

    "Keyboard shortcuts": """Ctrl+O   Choose folder
F5       Preview again
Ctrl+R   Rename
Ctrl+Z   Undo last run
Ctrl+S   Save Excel catalogue
Space    Tick / untick the selected rows
Enter    Edit the new name of the selected row
F1       Quick guide""",

    "Excel catalogue": """File ▸ Save Excel catalogue makes a spreadsheet of the whole folder:
type, file name (click to open the PDF), title, first author, year, journal,
DOI (click to open the paper online), standard number, folder and old name.
Rows the app was unsure about are yellow. A second sheet counts the files per type.

Save it after Rename to get the final names and folders.""",
}
ABOUT = f"""Academic PDF Renamer {R.__version__}

Renames research PDFs, standard methods, patents and PDFs inside ZIP files
from their own content, sorts them into type folders and finds duplicates.

Free and open source (MIT licence).
{R.GITHUB_URL}"""

LEGEND = """HOW TO USE

1  Browse… → choose a folder
2  Check the table
3  Press 2. Rename
   (Undo is always possible)

COLOURS

▌yellow   please check
▌purple   duplicate
▌grey     unchanged / skipped
▌red      could not read

IN THE TABLE

Double-click name → edit
Double-click type → change
Space → skip / include
Right-click → open PDF

Help ▸ Quick guide (F1)"""

OPTION_TIPS = {
    "rec": "Also read the folders inside the chosen folder.",
    "zip": "Look inside ZIP files. One PDF: the ZIP is renamed. Several PDFs: unpacked into a folder and renamed.",
    "cat": "Move files into folders by type: Research Articles, Reviews, Standard Methods, Books & Chapters, "
           "Theses, Patents, Product Sheets & Manuals, Unsorted.",
    "dup": "Files with exactly the same content are moved to a _Duplicates folder (one copy is kept). Nothing is deleted.",
    "onl": "Needs internet. Confirms title, author, year and journal on Crossref. Slower but more accurate.",
    "note": "Keep Arabic words such as هام or فكرة from the old file name.",
    "redo": "Also read files that are already named 'Author Year - Title'.",
    "bodies": "Your own standard organisations, separated by commas, e.g. KS, CODEX, OIV.",
    "chk": "Show only the rows the app is not sure about.",
    "zipdel": "After a ZIP with several PDFs has been unpacked, send the ZIP to the Recycle Bin (restorable).",
}


class ToolTip:
    def __init__(self, widget, text):
        self.widget, self.text, self.tip, self.job = widget, text, None, None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")

    def _schedule(self, _e=None):
        self.job = self.widget.after(600, self._show)

    def _show(self):
        if self.tip:
            return
        x = self.widget.winfo_rootx() + 10
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.tip = tk.Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        self.tip.wm_geometry(f"+{x}+{y}")
        tk.Label(self.tip, text=self.text, justify="left", background="#ffffe0", relief="solid", borderwidth=1,
                 wraplength=380, padx=6, pady=3).pack()

    def _hide(self, _e=None):
        if self.job:
            self.widget.after_cancel(self.job); self.job = None
        if self.tip:
            self.tip.destroy(); self.tip = None


def open_path(path: str) -> None:
    try:
        if os.name == "nt":
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Open", str(e))


# --------------------------------------------------------------------------------------
# Main window
# --------------------------------------------------------------------------------------
def gui() -> None:
    cfg = R.load_settings()
    root = tk.Tk()
    root.title(f"Academic PDF Renamer {R.__version__}")
    root.geometry(cfg.get("geometry", "1280x700"))
    root.minsize(900, 480)
    state = {"plans": [], "folder": "", "last_log": cfg.get("last_log", ""), "busy": False, "dirty": False}

    def v(name, default):
        return cfg.get(name, default)

    folder_var = tk.StringVar(value=v("folder", ""))
    rec_var = tk.BooleanVar(value=v("recursive", False))
    zip_var = tk.BooleanVar(value=v("zips", True))
    cat_var = tk.BooleanVar(value=v("categorize", False))
    dup_var = tk.BooleanVar(value=v("duplicates", True))
    onl_var = tk.BooleanVar(value=v("online", False))
    note_var = tk.BooleanVar(value=v("keep_notes", True))
    redo_var = tk.BooleanVar(value=v("redo", False))
    zipdel_var = tk.StringVar(value="recycle" if v("delete_zips", False) else "keep")
    bodies_var = tk.StringVar(value=v("extra_bodies", ""))
    only_check_var = tk.BooleanVar(value=False)
    tips_var = tk.BooleanVar(value=v("show_tips", True))
    status = tk.StringVar(value="Choose a folder with Browse… and its PDFs are read automatically.")

    def options() -> R.Options:
        return R.Options(recursive=rec_var.get(), online=onl_var.get(), keep_notes=note_var.get(),
                         skip_done=not redo_var.get(), zips=zip_var.get(), categorize=cat_var.get(),
                         duplicates=dup_var.get(), delete_zips=zipdel_var.get() == "recycle",
                         extra_bodies=[b for b in bodies_var.get().replace(";", ",").split(",") if b.strip()])

    def save_cfg():
        R.save_settings({
            "folder": folder_var.get(), "recursive": rec_var.get(), "zips": zip_var.get(),
            "categorize": cat_var.get(), "duplicates": dup_var.get(), "online": onl_var.get(),
            "keep_notes": note_var.get(), "redo": redo_var.get(), "delete_zips": zipdel_var.get() == "recycle",
            "extra_bodies": bodies_var.get(), "geometry": root.geometry(), "show_tips": tips_var.get(),
            "show_guide": cfg.get("show_guide", True), "last_log": state["last_log"]})

    # ---------------- top: folder ----------------
    top = ttk.Frame(root, padding=(8, 8, 8, 4)); top.pack(fill="x")
    ttk.Label(top, text="Folder:").pack(side="left")
    ent = ttk.Entry(top, textvariable=folder_var)
    ent.pack(side="left", padx=4, fill="x", expand=True)
    ent.bind("<Return>", lambda _e: preview())
    ttk.Button(top, text="Browse…", command=lambda: browse()).pack(side="left")

    # ---------------- options ----------------
    box = ttk.LabelFrame(root, text="Options", padding=(8, 2, 8, 6)); box.pack(fill="x", padx=8)
    r1 = ttk.Frame(box); r1.pack(fill="x")
    r2 = ttk.Frame(box); r2.pack(fill="x", pady=(2, 0))
    r3 = ttk.Frame(box); r3.pack(fill="x", pady=(4, 0))

    def opt(parent, text, var, tip, padx=(0, 14)):
        w = ttk.Checkbutton(parent, text=text, variable=var, command=lambda: options_changed())
        w.pack(side="left", padx=padx); ToolTip(w, OPTION_TIPS[tip])
        return w
    opt(r1, "Include subfolders", rec_var, "rec")
    opt(r1, "Include ZIP files", zip_var, "zip")
    opt(r1, "Sort into type folders", cat_var, "cat")
    opt(r1, f"Move exact duplicates to {R.DUP_FOLDER}", dup_var, "dup")
    opt(r1, "Check online (Crossref)", onl_var, "onl")
    opt(r2, "Keep Arabic notes from old names", note_var, "note")
    opt(r2, "Redo already-renamed files", redo_var, "redo")
    lab = ttk.Label(r2, text="After unpacking a ZIP:"); lab.pack(side="left", padx=(6, 4)); ToolTip(lab, OPTION_TIPS["zipdel"])
    ttk.Radiobutton(r2, text="keep original", value="keep", variable=zipdel_var, command=save_cfg).pack(side="left")
    w = ttk.Radiobutton(r2, text="send original to Recycle Bin", value="recycle", variable=zipdel_var, command=save_cfg)
    w.pack(side="left", padx=(6, 0)); ToolTip(w, OPTION_TIPS["zipdel"])
    lab = ttk.Label(r3, text="Extra standard bodies:"); lab.pack(side="left"); ToolTip(lab, OPTION_TIPS["bodies"])
    be = ttk.Entry(r3, textvariable=bodies_var, width=34); be.pack(side="left", padx=4); ToolTip(be, OPTION_TIPS["bodies"])
    be.bind("<FocusOut>", lambda _e: options_changed())
    ttk.Label(r3, text="e.g. KS, CODEX, OIV", foreground="#777").pack(side="left", padx=(0, 20))
    w = ttk.Checkbutton(r3, text="Show only rows to check", variable=only_check_var, command=lambda: refresh())
    w.pack(side="left"); ToolTip(w, OPTION_TIPS["chk"])

    # ---------------- bottom: buttons ----------------
    bottom = ttk.Frame(root, padding=8); bottom.pack(side="bottom", fill="x")
    pbar = ttk.Progressbar(bottom, length=200)

    # ---------------- middle: table + tips ----------------
    mid = ttk.Frame(root); mid.pack(fill="both", expand=True, padx=8, pady=6)
    tips = tk.Text(mid, width=30, wrap="word", relief="flat", background="#f4f6f8", padx=10, pady=8,
                   font=("Segoe UI", 9) if os.name == "nt" else None)
    tips.insert("1.0", LEGEND)
    for word, colour in (("yellow", "#b58900"), ("purple", "#7b3fa0"), ("grey", "#888888"), ("red", "#c00000")):
        start = tips.search("▌" + word, "1.0")
        if start:
            tips.tag_add(word, start, f"{start}+1c"); tips.tag_configure(word, foreground=colour)
    for head in ("HOW TO USE", "COLOURS", "IN THE TABLE"):
        start = tips.search(head, "1.0")
        tips.tag_add("h", start, f"{start}+{len(head)}c")
    tips.tag_configure("h", font=("Segoe UI", 9, "bold") if os.name == "nt" else ("TkDefaultFont", 9, "bold"))
    tips.configure(state="disabled")

    cols = ("use", "check", "old", "new", "type", "year", "author", "source")
    tree = ttk.Treeview(mid, columns=cols, show="headings", selectmode="extended")
    for c, w_, t in [("use", 40, "Use"), ("check", 55, "Check"), ("old", 290, "Current name"),
                     ("new", 430, "New name (double-click to edit)"), ("type", 150, "Type / folder"),
                     ("year", 50, "Year"), ("author", 110, "Author"), ("source", 80, "From")]:
        tree.heading(c, text=t); tree.column(c, width=w_, anchor="w", stretch=c in ("old", "new"))
    sb = ttk.Scrollbar(mid, orient="vertical", command=tree.yview); tree.configure(yscrollcommand=sb.set)

    def layout_mid():
        for wd in (tree, sb, tips):
            wd.pack_forget()
        if tips_var.get():
            tips.pack(side="right", fill="y", padx=(6, 0))
        tree.pack(side="left", fill="both", expand=True); sb.pack(side="left", fill="y")
    layout_mid()
    tree.tag_configure("check", background="#fff2cc")
    tree.tag_configure("duplicate", foreground="#7b3fa0")
    tree.tag_configure("skip", foreground="#888"); tree.tag_configure("same", foreground="#888")
    tree.tag_configure("error", foreground="#c00")

    def row_values(p: R.Plan):
              if p.status in ("rename", "duplicate"):
            use = "☑"
        elif p.status == "skip" and p.reason == "unticked":
            use = "☐"
        else:
            use = ""
        if p.status == "duplicate":
            new = f"{R.DUP_FOLDER} \\ {p.new_name}"
        elif p.status == "rename":
            new = p.new_name
        else:
            new = p.reason or "unchanged"
        typ = "Duplicate" if p.status == "duplicate" else (p.category or p.info.kind or "")
        return (use, "check" if p.check else "", p.old_name, new, typ, p.info.year, p.info.author, p.info.source)

    def refresh():
        sel = tree.selection()
        tree.delete(*tree.get_children())
        only = only_check_var.get()
        for i, p in enumerate(state["plans"]):
            if only and not (p.check or p.status == "error" or (p.status == "skip" and "no title" in p.reason)):
                continue
            tags = ("check",) if p.check else (p.status,)
            tree.insert("", "end", iid=str(i), values=row_values(p), tags=tags)
        keep = [s for s in sel if tree.exists(s)]
        if keep:
            tree.selection_set(keep)
        c = Counter(p.status for p in state["plans"])
        n_check = sum(p.check for p in state["plans"])
        n_unpack = len({p.path for p in state["plans"] if p.kind == "member" and p.status == "rename"})
        parts = [f"{c['rename']} to rename/move"]
        if c["duplicate"]:
            parts.append(f"{c['duplicate']} duplicates")
        if n_unpack:
            parts.append(f"{n_unpack} ZIPs to unpack")
        parts += [f"{c['same']} unchanged", f"{c['skip']} skipped", f"{c['error']} errors"]
        if n_check:
            parts.append(f"{n_check} to check (yellow)")
        status.set(" · ".join(parts))

    # ---------------- actions ----------------
    def options_changed():
        save_cfg()
        if state["plans"]:
            state["dirty"] = True
            status.set("Options changed: press 1. Preview again (F5) to apply them.")

    def browse():
        d = filedialog.askdirectory(initialdir=folder_var.get() or None)
        if d:
            folder_var.set(os.path.normpath(d))
            preview()

    def preview():
        f = folder_var.get().strip()
        if not os.path.isdir(f):
            messagebox.showwarning("Folder", "Please choose an existing folder."); return
        if state["busy"]:
            return
        state.update(busy=True, folder=f, plans=[], dirty=False)
        save_cfg(); refresh()
        pbar.pack(side="right"); btn_prev.state(["disabled"]); btn_ren.state(["disabled"])
        opts = options()

        def prog(i, n, p):
            root.after(0, lambda: (pbar.configure(maximum=max(n, 1), value=i),
                                   status.set(f"Reading {i}/{n}: {os.path.basename(p)}")))

        def work():
            try:
                plans = R.plan_folder(f, progress=prog, opts=opts)
                state["plans"] = plans
                root.after(0, refresh)
            except Exception as e:
                root.after(0, lambda e=e: messagebox.showerror("Error", str(e)))
            finally:
                def done():
                       def toggle_rows(iids):
        for iid in iids:
            p = state["plans"][int(iid)]
            if p.status in ("rename", "duplicate"):
                p._was = (p.status, p.reason)  # type: ignore[attr-defined]
                p.status, p.reason = "skip", "unticked"
            elif p.status == "skip" and p.reason == "unticked":
                p.status, p.reason = getattr(p, "_was", ("rename", ""))
        refresh()

    def toggle(_e=None):
        toggle_rows(tree.selection())
        return "break"

    def on_click(event):
        if tree.identify_region(event.x, event.y) != "cell" or tree.identify_column(event.x) != "#1":
            return None
        tree.focus_set()
        toggle_rows([tree.identify_row(event.y)])
        return "break"
                p.status, p.reason = "skip", "unticked"
            elif p.status == "skip" and p.reason == "unticked":
                p.status, p.reason = getattr(p, "_was", ("rename", ""))
        refresh()
        return "break"

    def edit_name(iid):
        p = state["plans"][int(iid)]
        if p.status not in ("rename", "skip", "same"):
            return
        tree.see(iid)
        bbox = tree.bbox(iid, "new")
        if not bbox:
            return
        x, y, w_, h = bbox
        e = ttk.Entry(tree); e.insert(0, p.new_name); e.place(x=x, y=y, width=w_, height=h); e.focus()
        e.select_range(0, len(os.path.splitext(p.new_name)[0]))

        def done(_=None):
            ext = os.path.splitext(p.new_name)[1] or ".pdf"
            val = R.safe_filename(e.get())
            if val:
                if not val.lower().endswith(ext.lower()):
                    val += ext
                p.new_name, p.status, p.reason = val, "rename", ""
            e.destroy(); R.resolve_names(state["plans"]); refresh()
        e.bind("<Return>", done); e.bind("<FocusOut>", done); e.bind("<Escape>", lambda _: e.destroy())

    def set_type(iid, cat):
        p = state["plans"][int(iid)]
        if p.status in ("error", "duplicate"):
            return
        p.info.kind = cat
        if cat_var.get():
            base = os.path.dirname(p.path)
            if os.path.basename(base) in R.CATEGORIES:
                base = os.path.dirname(base)
            p.category, p.target_dir = cat, os.path.join(base, cat)
            if p.status in ("same", "skip") and p.kind != "member":
                p.status, p.reason = "rename", f"move to {cat}"
            if p.status == "same" and p.kind != "member":
                p.status = "rename"
        p.info.confidence = max(p.info.confidence, R.CHECK_BELOW)   # you checked it
        R.resolve_names(state["plans"]); refresh()

    def edit_type(iid):
        bbox = tree.bbox(iid, "type")
        if not bbox:
            return
        x, y, w_, h = bbox
        cb = ttk.Combobox(tree, values=R.CATEGORIES, state="readonly")
        p = state["plans"][int(iid)]
        cb.set(p.category or p.info.kind or "Unsorted")
        cb.place(x=x, y=y, width=max(w_, 170), height=h); cb.focus()

        def done(_=None):
            val = cb.get(); cb.destroy()
            if val:
                set_type(iid, val)
        cb.bind("<<ComboboxSelected>>", done); cb.bind("<Escape>", lambda _: cb.destroy())
        cb.bind("<FocusOut>", lambda _: cb.destroy())

    def on_double(event):
        iid = tree.identify_row(event.y)
        if not iid:
            return
        col = tree.identify_column(event.x)
              if col == "#1":
            return on_click(event)
        elif col == "#5":
            edit_type(iid)
        elif col in ("#3",):
            open_row(iid)
        else:
            edit_name(iid)

    def open_row(iid, folder=False):
        p = state["plans"][int(iid)]
        path = p.final_path or p.path
        if not os.path.exists(path):
            path = p.path
        open_path(os.path.dirname(path) if folder else path)

    menu = tk.Menu(root, tearoff=0)
    type_menu = tk.Menu(menu, tearoff=0)

    def on_right(event):
        iid = tree.identify_row(event.y)
        if not iid:
            return
        if iid not in tree.selection():
            tree.selection_set(iid)
        menu.delete(0, "end"); type_menu.delete(0, "end")
        menu.add_command(label="Open PDF / ZIP", command=lambda: open_row(iid))
        menu.add_command(label="Open containing folder", command=lambda: open_row(iid, True))
        menu.add_separator()
        menu.add_command(label="Edit new name", command=lambda: edit_name(iid))
        for cat in R.CATEGORIES:
            type_menu.add_command(label=cat, command=lambda c=cat: [set_type(i, c) for i in tree.selection()])
        menu.add_cascade(label="Change type", menu=type_menu)
        menu.add_command(label="Tick / untick (Space)", command=toggle)
        menu.tk_popup(event.x_root, event.y_root)

    def apply():
        plans = state["plans"]
        todo = [p for p in plans if p.status in ("rename", "duplicate")]
        if not todo:
            messagebox.showinfo("Rename", "Nothing to rename. Choose a folder first, or tick some rows."); return
        if state["dirty"] and not messagebox.askyesno(
                "Options changed", "You changed options after the preview.\nRename with the preview as it is?"):
            return
        opts = options()
        moves = sum(1 for p in todo if p.status == "rename" and p.target_dir and p.kind != "member")
        dups = sum(1 for p in todo if p.status == "duplicate")
        zips = {p.path for p in plans if p.kind == "member" and p.status == "rename"}
        lines = [f"• {sum(1 for p in todo if p.status == 'rename')} files renamed"]
        if moves:
            lines.append(f"• {moves} of them moved into type folders")
        if dups:
            lines.append(f"• {dups} exact duplicates moved to {R.DUP_FOLDER}")
        if zips:
            lines.append(f"• {len(zips)} ZIP files unpacked" +
                         (" and sent to the Recycle Bin" if opts.delete_zips else " (originals kept)"))
        if not messagebox.askyesno("Rename", "This will do:\n\n" + "\n".join(lines) +
                                   "\n\nYou can undo it afterwards with Undo last run."):
            return
        status.set("Renaming…"); root.update_idletasks()
        try:
            log, n, errs = R.apply_plans(plans, state["folder"], opts)
        except Exception as e:
            messagebox.showerror("Error", str(e)); return
        state["last_log"] = log; save_cfg()
        msg = f"Done: {n} files renamed or moved.\nUndo log saved in the folder:\n{os.path.basename(log)}"
        if errs:
            msg += "\n\nProblems:\n" + "\n".join(errs[:15])
        msg += "\n\nSave an Excel catalogue of these files now?"
        if messagebox.askyesno("Done", msg):
            export_xlsx()
        for p in plans:          # show the result: everything done is now "unchanged"
            if p.status in ("rename", "duplicate") and p.final_path:
                p.status, p.reason = "same", "done"
        refresh(); status.set(f"Renamed or moved {n} files. Press Undo last run to reverse.")

    def do_undo():
        log = state["last_log"] if state["last_log"] and os.path.exists(state["last_log"]) else ""
        if not log and state["folder"]:
            log = R.latest_undo_log(state["folder"])
        if not log:
            log = filedialog.askopenfilename(initialdir=state["folder"] or folder_var.get() or None,
                                             title="Choose an undo log",
                                             filetypes=[("Undo log", f"{R.UNDO_PREFIX}*.json"), ("JSON", "*.json")])
        if not log:
            return
        if not messagebox.askyesno("Undo", f"Undo the run saved in\n{os.path.basename(log)} ?"):
            return
        n, errs = R.undo(log)
        state["last_log"] = ""; save_cfg()
        messagebox.showinfo("Undo", f"Restored {n} files." + ("\n\n" + "\n".join(errs[:15]) if errs else ""))
        state["plans"] = []; refresh(); status.set(f"Undone: {n} files restored.")

    def export_xlsx():
        if not state["plans"]:
            messagebox.showinfo("Catalogue", "Preview a folder first."); return
        name = f"Library catalogue {os.path.basename(state['folder'].rstrip(os.sep)) or 'PDFs'}.xlsx"
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialdir=state["folder"], initialfile=name,
                                         filetypes=[("Excel", "*.xlsx")])
        if p:
            try:
                R.save_catalogue(state["plans"], p)
                if messagebox.askyesno("Catalogue", f"Saved:\n{p}\n\nOpen it now?"):
                    open_path(p)
            except Exception as e:
                messagebox.showerror("Catalogue", str(e))

    def export_csv():
        if not state["plans"]:
            return
        p = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if p:
            R.save_csv(state["plans"], p)

    # ---------------- help windows ----------------
    def show_help(topic: str, first_run: bool = False):
        win = tk.Toplevel(root)
        win.title(f"Help - {topic}")
        win.transient(root)
        txt = tk.Text(win, wrap="none", width=100, height=min(32, HELP[topic].count("\n") + 3), padx=14, pady=10,
                      font=("Consolas", 10) if os.name == "nt" else ("TkFixedFont", 10), relief="flat")
        txt.insert("1.0", HELP[topic]); txt.configure(state="disabled")
        txt.pack(fill="both", expand=True)
        bar = ttk.Frame(win, padding=8); bar.pack(fill="x")
        if topic == "Quick guide":
            show_var = tk.BooleanVar(value=cfg.get("show_guide", True))

            def keep_choice():
                cfg["show_guide"] = show_var.get(); save_cfg()
            ttk.Checkbutton(bar, text="Show this guide when the app starts", variable=show_var,
                            command=keep_choice).pack(side="left")
        ttk.Button(bar, text="Close", command=win.destroy).pack(side="right")
        win.bind("<Escape>", lambda _e: win.destroy())
        win.focus_set()

    def check_updates():
        def work():
            import json
            import urllib.request
            try:
                url = "https://api.github.com/repos/meyadw/academic-pdf-renamer/releases/latest"
                req = urllib.request.Request(url, headers={"User-Agent": "academic-pdf-renamer"})
                with urllib.request.urlopen(req, timeout=8) as r:
                    tag = json.load(r).get("tag_name", "").lstrip("v")
                def show():
                    def ver(s):
                        return tuple(int(x) for x in s.split(".") if x.isdigit())
                    if tag and ver(tag) > ver(R.__version__):
                        if messagebox.askyesno("Update", f"Version {tag} is available (you have {R.__version__}).\n"
                                                         "Open the download page?"):
                            webbrowser.open(R.GITHUB_URL + "/releases/latest")
                    else:
                        messagebox.showinfo("Update", f"You have the latest version ({R.__version__}).")
                root.after(0, show)
            except Exception:
                root.after(0, lambda: webbrowser.open(R.GITHUB_URL + "/releases/latest"))
        threading.Thread(target=work, daemon=True).start()

    # ---------------- menus ----------------
    mb = tk.Menu(root)
    fm = tk.Menu(mb, tearoff=0)
    fm.add_command(label="Choose folder…", accelerator="Ctrl+O", command=browse)
    fm.add_command(label="Preview again", accelerator="F5", command=preview)
    fm.add_command(label="Rename", accelerator="Ctrl+R", command=apply)
    fm.add_command(label="Undo last run", accelerator="Ctrl+Z", command=do_undo)
    fm.add_separator()
    fm.add_command(label="Save Excel catalogue…", accelerator="Ctrl+S", command=export_xlsx)
    fm.add_command(label="Save preview as CSV…", command=export_csv)
    fm.add_separator()
    fm.add_command(label="Exit", command=lambda: close())
    mb.add_cascade(label="File", menu=fm)
    hm = tk.Menu(mb, tearoff=0)
    hm.add_command(label="Quick guide", accelerator="F1", command=lambda: show_help("Quick guide"))
    for topic in ("How names are built", "What the options do", "Standard bodies", "Excel catalogue", "Keyboard shortcuts"):
        hm.add_command(label=topic, command=lambda t=topic: show_help(t))
    hm.add_checkbutton(label="Show tips panel", variable=tips_var, command=lambda: (layout_mid(), save_cfg()))
    hm.add_separator()
    hm.add_command(label="Open project page (GitHub)", command=lambda: webbrowser.open(R.GITHUB_URL))
    hm.add_command(label="Check for updates", command=check_updates)
    hm.add_command(label="About", command=lambda: messagebox.showinfo("About", ABOUT))
    mb.add_cascade(label="Help", menu=hm)
    root.config(menu=mb)

    # ---------------- buttons ----------------
    btn_prev = ttk.Button(bottom, text="1. Preview again", command=preview); btn_prev.pack(side="left")
    ttk.Button(bottom, text="Tick/untick (Space)", command=toggle).pack(side="left", padx=4)
    btn_ren = ttk.Button(bottom, text="2. Rename", command=apply); btn_ren.pack(side="left", padx=4)
    ttk.Button(bottom, text="Undo last run", command=do_undo).pack(side="left", padx=4)
    ttk.Button(bottom, text="Save Excel catalogue", command=export_xlsx).pack(side="left", padx=4)
    ttk.Label(bottom, textvariable=status).pack(side="left", padx=12)

    tree.bind("<Button-1>", on_click)
    tree.bind("<Double-1>", on_double)
    tree.bind("<space>", toggle)
    tree.bind("<Return>", lambda _e: tree.selection() and edit_name(tree.selection()[0]))
    tree.bind("<Button-3>", on_right)
    tree.bind("<Button-2>", on_right)
    root.bind("<Control-o>", lambda _e: browse())
    root.bind("<F5>", lambda _e: preview())
    root.bind("<Control-r>", lambda _e: apply())
    root.bind("<Control-z>", lambda _e: do_undo() if root.focus_get() not in (ent, be) else None)
    root.bind("<Control-s>", lambda _e: export_xlsx())
    root.bind("<F1>", lambda _e: show_help("Quick guide"))

    def close():
        save_cfg(); root.destroy()
    root.protocol("WM_DELETE_WINDOW", close)
    if cfg.get("show_guide", True):
        root.after(400, lambda: show_help("Quick guide", first_run=True))
    root.mainloop()


if __name__ == "__main__":
    gui()
