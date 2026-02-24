"""
Dataset Splitter — Professional GUI.

Run this file to launch the application:
    python dataset_splitter.py

Features
--------
* Multi-file selection via browse dialog or drag-and-drop (windnd / tkinterdnd2).
* Duplicate-file prevention (normalised path comparison).
* Per-file AND overall progress bars with percentage labels.
* Sequential processing in a background thread — GUI stays responsive.
* Professional dark-themed UI with clean spacing and section layout.
* All heavy lifting delegated to ``splitter_engine.py``.
"""

from __future__ import annotations

import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import List

# ── Optional drag-and-drop back-ends ──────────────────────────────────────
HAS_DND    = False
HAS_WINDND = False

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore
    HAS_DND = True
except Exception:
    pass

try:
    import windnd  # type: ignore
    HAS_WINDND = True
except Exception:
    pass

# ── Import the engine (must live next to this file) ───────────────────────
from splitter_engine import SUPPORTED_EXTENSIONS, FILETYPES, split_file


# ═══════════════════════════════════════════════════════════════════════════
# Colour palette (Catppuccin Mocha-inspired)
# ═══════════════════════════════════════════════════════════════════════════
_C = {
    "bg":           "#1e1e2e",
    "surface":      "#252540",
    "surface2":     "#2e2e4a",
    "border":       "#414168",
    "border_hi":    "#6c7cff",
    "text":         "#cdd6f4",
    "text_dim":     "#8888aa",
    "accent":       "#6c7cff",
    "accent_hi":    "#8b98ff",
    "green":        "#a6e3a1",
    "green_hi":     "#94e2d5",
    "red":          "#f38ba8",
    "yellow":       "#f9e2af",
    "entry_bg":     "#181825",
    "trough":       "#11111b",
}


# ═══════════════════════════════════════════════════════════════════════════
# Application class
# ═══════════════════════════════════════════════════════════════════════════
class DatasetSplitterApp:
    """Main GUI for the Dataset Splitter."""

    # ── Construction ──────────────────────────────────────────────────────
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Dataset Splitter")
        self.root.geometry("920x720")
        self.root.minsize(760, 600)
        self.root.configure(bg=_C["bg"])

        # State
        self._files: List[str] = []          # absolute paths
        self._norm_set: set[str] = set()     # normalised paths for dedup
        self._id_counter = 0                 # treeview iid generator
        self._path_to_iid: dict[str, str] = {}   # norm_path -> iid
        self.output_format = tk.StringVar(value="xlsx")
        self.is_running = False

        self._build_styles()
        self._build_ui()
        self._setup_dnd()

    # ── Styles ────────────────────────────────────────────────────────────
    def _build_styles(self) -> None:
        s = ttk.Style()
        s.theme_use("clam")

        # Frames / labels
        s.configure("TFrame",        background=_C["bg"])
        s.configure("TLabel",        background=_C["bg"], foreground=_C["text"],
                    font=("Segoe UI", 10))
        s.configure("Title.TLabel",  background=_C["bg"], foreground=_C["accent"],
                    font=("Segoe UI", 18, "bold"))
        s.configure("Sub.TLabel",    background=_C["bg"], foreground=_C["text_dim"],
                    font=("Segoe UI", 9))
        s.configure("Sec.TLabel",    background=_C["bg"], foreground=_C["text"],
                    font=("Segoe UI", 10, "bold"))

        # Generic buttons
        s.configure("TButton", background=_C["surface2"], foreground=_C["text"],
                    font=("Segoe UI", 9), borderwidth=0, padding=(10, 5),
                    focuscolor=_C["accent"])
        s.map("TButton",
              background=[("active", _C["border"]), ("disabled", _C["bg"])],
              foreground=[("disabled", _C["text_dim"])])

        # Primary (Run) button
        s.configure("Run.TButton", background=_C["green"], foreground="#1e1e2e",
                    font=("Segoe UI", 12, "bold"), padding=(24, 10))
        s.map("Run.TButton",
              background=[("active", _C["green_hi"]), ("disabled", _C["surface2"])],
              foreground=[("disabled", _C["text_dim"])])

        # Danger button
        s.configure("Danger.TButton", background=_C["red"], foreground="#1e1e2e",
                    font=("Segoe UI", 9, "bold"), padding=(8, 4))
        s.map("Danger.TButton",
              background=[("active", "#ff8fa3"), ("disabled", _C["surface2"])])

        # Progress bars
        s.configure("File.Horizontal.TProgressbar",
                    troughcolor=_C["trough"], background=_C["accent"],
                    borderwidth=0, thickness=8)
        s.configure("Overall.Horizontal.TProgressbar",
                    troughcolor=_C["trough"], background=_C["green"],
                    borderwidth=0, thickness=12)

        # Treeview
        s.configure("Treeview",
                    background=_C["surface"], foreground=_C["text"],
                    fieldbackground=_C["surface"], borderwidth=0,
                    font=("Segoe UI", 9), rowheight=28)
        s.configure("Treeview.Heading",
                    background=_C["surface2"], foreground=_C["text_dim"],
                    font=("Segoe UI", 9, "bold"), borderwidth=0, relief="flat")
        s.map("Treeview",
              background=[("selected", _C["border"])],
              foreground=[("selected", _C["text"])])

        # Combobox
        s.configure("TCombobox",
                    fieldbackground=_C["entry_bg"], background=_C["surface2"],
                    foreground=_C["text"], borderwidth=0)

        # Separator
        s.configure("TSeparator", background=_C["border"])

    # ── UI Layout ─────────────────────────────────────────────────────────
    def _build_ui(self) -> None:
        main = ttk.Frame(self.root)
        main.pack(fill="both", expand=True, padx=22, pady=16)

        # ── Header ────────────────────────────────────────────────────
        hdr = ttk.Frame(main)
        hdr.pack(fill="x", pady=(0, 6))
        ttk.Label(hdr, text="Dataset Splitter", style="Title.TLabel"
                  ).pack(side="left")
        ttk.Label(hdr,
                  text="Split large datasets into Excel-compatible chunks  "
                       "(<= 1,048,570 rows)",
                  style="Sub.TLabel").pack(side="left", padx=(14, 0), pady=(6, 0))

        ttk.Separator(main, orient="horizontal").pack(fill="x", pady=(0, 10))

        # ── Drop zone ────────────────────────────────────────────────
        self._drop_frame = tk.Frame(
            main, bg=_C["surface"], highlightbackground=_C["border"],
            highlightthickness=2, bd=0, cursor="hand2",
        )
        self._drop_frame.pack(fill="x", ipady=16, pady=(0, 10))

        self._drop_label = tk.Label(
            self._drop_frame,
            text="Drag & drop files here  --  or click to browse",
            bg=_C["surface"], fg=_C["text_dim"],
            font=("Segoe UI", 11), cursor="hand2",
        )
        self._drop_label.pack(expand=True)

        self._drop_frame.bind("<Button-1>", lambda _: self._browse())
        self._drop_label.bind("<Button-1>", lambda _: self._browse())

        # ── File list ─────────────────────────────────────────────────
        list_hdr = ttk.Frame(main)
        list_hdr.pack(fill="x", pady=(0, 4))
        ttk.Label(list_hdr, text="Selected Files", style="Sec.TLabel"
                  ).pack(side="left")
        self._count_lbl = ttk.Label(list_hdr, text="(0 files)",
                                    style="Sub.TLabel")
        self._count_lbl.pack(side="left", padx=(8, 0))

        btn_bar = ttk.Frame(list_hdr)
        btn_bar.pack(side="right")
        ttk.Button(btn_bar, text="+ Add Files",
                   command=self._browse).pack(side="left", padx=2)
        ttk.Button(btn_bar, text="Remove Selected",
                   command=self._remove_sel).pack(side="left", padx=2)
        ttk.Button(btn_bar, text="Clear All", style="Danger.TButton",
                   command=self._clear_all).pack(side="left", padx=2)

        tree_box = tk.Frame(main, bg=_C["surface"], bd=0)
        tree_box.pack(fill="both", expand=False, pady=(0, 8))

        cols = ("name", "size", "status")
        self._tree = ttk.Treeview(tree_box, columns=cols, show="headings",
                                  height=6, selectmode="extended")
        self._tree.heading("name",   text="File Name")
        self._tree.heading("size",   text="Size")
        self._tree.heading("status", text="Status")
        self._tree.column("name",   width=420, minwidth=200)
        self._tree.column("size",   width=100, minwidth=70,  anchor="e")
        self._tree.column("status", width=220, minwidth=100, anchor="center")

        vsb = ttk.Scrollbar(tree_box, orient="vertical",
                             command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self._tree.pack(side="left", fill="both", expand=True)

        # Delete key removes selected items
        self._tree.bind("<Delete>", lambda _: self._remove_sel())

        ttk.Separator(main, orient="horizontal").pack(fill="x", pady=(0, 8))

        # ── Options row ──────────────────────────────────────────────
        opts = ttk.Frame(main)
        opts.pack(fill="x", pady=(0, 10))
        ttk.Label(opts, text="Output format:").pack(side="left")
        fmt = ttk.Combobox(opts, textvariable=self.output_format,
                           values=["xlsx", "csv"], state="readonly",
                           width=8, font=("Segoe UI", 10))
        fmt.pack(side="left", padx=(8, 14))
        ttk.Label(opts,
                  text="XLSX preserves data types  |  "
                       "CSV is faster for very large files",
                  style="Sub.TLabel").pack(side="left")

        # ── Run button ───────────────────────────────────────────────
        self._run_btn = ttk.Button(main, text=">>  Split All Files",
                                   style="Run.TButton", command=self._run)
        self._run_btn.pack(pady=(0, 12))

        # ── Progress section ─────────────────────────────────────────
        prog = ttk.Frame(main)
        prog.pack(fill="x", pady=(0, 6))

        # File progress
        fp_row = ttk.Frame(prog)
        fp_row.pack(fill="x", pady=(0, 2))
        self._fp_label = ttk.Label(fp_row, text="Current file: --",
                                   style="Sub.TLabel")
        self._fp_label.pack(side="left")
        self._fp_pct = ttk.Label(fp_row, text="", style="Sub.TLabel")
        self._fp_pct.pack(side="right")
        self._fp_bar = ttk.Progressbar(prog, mode="determinate",
                                       style="File.Horizontal.TProgressbar")
        self._fp_bar.pack(fill="x", pady=(0, 8))

        # Overall progress
        op_row = ttk.Frame(prog)
        op_row.pack(fill="x", pady=(0, 2))
        self._op_label = ttk.Label(op_row, text="Overall progress:",
                                   style="Sub.TLabel")
        self._op_label.pack(side="left")
        self._op_pct = ttk.Label(op_row, text="", style="Sub.TLabel")
        self._op_pct.pack(side="right")
        self._op_bar = ttk.Progressbar(prog, mode="determinate",
                                       style="Overall.Horizontal.TProgressbar")
        self._op_bar.pack(fill="x", pady=(0, 6))

        ttk.Separator(main, orient="horizontal").pack(fill="x", pady=(0, 6))

        # ── Log area ─────────────────────────────────────────────────
        ttk.Label(main, text="Log", style="Sec.TLabel").pack(anchor="w")
        log_box = tk.Frame(main, bg=_C["entry_bg"], bd=0)
        log_box.pack(fill="both", expand=True, pady=(4, 0))

        self._log_text = tk.Text(
            log_box, wrap="word", font=("Consolas", 9),
            bg=_C["entry_bg"], fg=_C["text"], insertbackground=_C["text"],
            relief="flat", bd=8, state="disabled",
        )
        lsb = ttk.Scrollbar(log_box, command=self._log_text.yview)
        self._log_text.configure(yscrollcommand=lsb.set)
        lsb.pack(side="right", fill="y")
        self._log_text.pack(side="left", fill="both", expand=True)

    # ── Drag-and-drop setup ───────────────────────────────────────────────
    def _setup_dnd(self) -> None:
        if HAS_DND:
            try:
                for w in (self._drop_frame, self._drop_label):
                    w.drop_target_register(DND_FILES)  # type: ignore[attr-defined]
                    w.dnd_bind("<<Drop>>", self._on_tkdnd_drop)  # type: ignore[attr-defined]
            except Exception:
                pass

        if HAS_WINDND:
            try:
                windnd.hook_dropfiles(self.root, func=self._on_windnd_drop)
            except Exception:
                pass

    def _on_tkdnd_drop(self, event) -> None:
        paths = self._parse_drop_data(event.data.strip())
        self._add_files(paths)

    def _on_windnd_drop(self, file_list) -> None:
        paths: list[str] = []
        for item in file_list:
            p = item.decode("utf-8", errors="replace") if isinstance(item, bytes) else str(item)
            paths.append(p)
        # windnd calls from the main thread so schedule to avoid races
        self.root.after(0, lambda: self._add_files(paths))

    @staticmethod
    def _parse_drop_data(raw: str) -> list[str]:
        """Parse tkdnd drop data - handles {C:/path with spaces} syntax."""
        paths: list[str] = []
        i = 0
        while i < len(raw):
            if raw[i] == "{":
                end = raw.index("}", i)
                paths.append(raw[i + 1 : end])
                i = end + 2
            elif raw[i] == " ":
                i += 1
            else:
                end = raw.find(" ", i)
                if end == -1:
                    end = len(raw)
                paths.append(raw[i:end])
                i = end + 1
        return paths

    # ── File list management ──────────────────────────────────────────────
    def _add_files(self, paths: list[str]) -> None:
        added = dups = unsup = missing = 0
        for p in paths:
            p = p.strip()
            if not p:
                continue
            norm = os.path.normcase(os.path.abspath(p))
            ext = os.path.splitext(p)[1].lower()

            if norm in self._norm_set:
                dups += 1
                continue
            if ext not in SUPPORTED_EXTENSIONS:
                unsup += 1
                continue
            if not os.path.isfile(p):
                missing += 1
                continue

            absp = os.path.abspath(p)
            self._files.append(absp)
            self._norm_set.add(norm)

            self._id_counter += 1
            iid = str(self._id_counter)
            self._path_to_iid[norm] = iid

            size_str = self._fmt_size(os.path.getsize(absp))
            self._tree.insert("", "end", iid=iid,
                              values=(os.path.basename(absp), size_str,
                                      "Pending"))
            added += 1

        self._refresh_count()

        parts: list[str] = []
        if added:
            parts.append(f"{added} file(s) added")
        if dups:
            parts.append(f"{dups} duplicate(s) skipped")
        if unsup:
            parts.append(f"{unsup} unsupported skipped")
        if missing:
            parts.append(f"{missing} not found")
        if parts:
            self._log("  |  ".join(parts))

    def _browse(self) -> None:
        self.root.focus_force()
        self.root.update()
        try:
            paths = filedialog.askopenfilenames(
                parent=self.root,
                title="Select dataset file(s)",
                filetypes=FILETYPES,
            )
        except Exception:
            paths = ()
        if paths:
            self._add_files(list(paths))

    def _remove_sel(self) -> None:
        sel = self._tree.selection()
        if not sel:
            return
        iids_to_remove = set(sel)
        # Rebuild file list and norm set
        new_files: list[str] = []
        new_norms: set[str] = set()
        new_map: dict[str, str] = {}
        for f in self._files:
            norm = os.path.normcase(os.path.abspath(f))
            iid = self._path_to_iid.get(norm, "")
            if iid in iids_to_remove:
                self._tree.delete(iid)
            else:
                new_files.append(f)
                new_norms.add(norm)
                new_map[norm] = iid
        self._files = new_files
        self._norm_set = new_norms
        self._path_to_iid = new_map
        self._refresh_count()

    def _clear_all(self) -> None:
        for iid in self._tree.get_children():
            self._tree.delete(iid)
        self._files.clear()
        self._norm_set.clear()
        self._path_to_iid.clear()
        self._refresh_count()

    def _refresh_count(self) -> None:
        n = len(self._files)
        self._count_lbl.configure(
            text=f"({n} file{'s' if n != 1 else ''})"
        )
        if n:
            self._drop_label.config(
                text=f"{n} file{'s' if n != 1 else ''} selected  --  "
                     f"drop more or click to add"
            )
        else:
            self._drop_label.config(
                text="Drag & drop files here  --  or click to browse"
            )

    # ── Run / process ─────────────────────────────────────────────────────
    def _run(self) -> None:
        if self.is_running:
            return
        if not self._files:
            messagebox.showwarning("No files",
                                   "Please add at least one file to split.",
                                   parent=self.root)
            return

        self.is_running = True
        self._run_btn.configure(state="disabled")
        self._fp_bar["value"] = 0
        self._op_bar["value"] = 0
        self._fp_pct.configure(text="")
        self._op_pct.configure(text="")

        t = threading.Thread(target=self._process_all, daemon=True)
        t.start()

    def _process_all(self) -> None:
        total = len(self._files)
        fmt = self.output_format.get()
        ok = fail = 0

        self._log("=" * 60)
        self._log(f"Starting split of {total} file(s)  |  "
                  f"Format: {fmt.upper()}")
        self._log("=" * 60)

        for idx, fpath in enumerate(self._files):
            norm = os.path.normcase(os.path.abspath(fpath))
            iid  = self._path_to_iid.get(norm, "")
            base = os.path.basename(fpath)

            # Update tree status
            self.root.after(0, lambda i=iid: self._tree_status(i, ">> Processing..."))

            # Reset file progress
            self.root.after(0, lambda b=base: self._fp_label.configure(
                text=f"Current file: {b}"))
            self.root.after(0, lambda: self._fp_bar.configure(value=0))
            self.root.after(0, lambda: self._fp_pct.configure(text="0 %"))

            self._log(f"\n[{idx + 1}/{total}]  {base}")
            self._log("-" * 40)

            # Progress callback with throttling
            _last_pct = [-1]

            def _file_prog(pct: int, _idx: int = idx) -> None:
                if pct == _last_pct[0]:
                    return
                _last_pct[0] = pct
                overall = int((_idx + pct / 100) / total * 100)
                self.root.after(0, lambda p=pct:     self._fp_bar.configure(value=p))
                self.root.after(0, lambda p=pct:     self._fp_pct.configure(text=f"{p} %"))
                self.root.after(0, lambda o=overall:  self._op_bar.configure(value=o))
                self.root.after(0, lambda o=overall:  self._op_pct.configure(text=f"{o} %"))

            result = split_file(
                fpath,
                output_format=fmt,
                progress_fn=_file_prog,
                log_fn=self._log,
            )

            if result.success:
                ok += 1
                self.root.after(0, lambda i=iid, r=result:
                                self._tree_status(i, f"Done - {r.num_parts} part(s)"))
            else:
                fail += 1
                err = (result.error or "unknown")[:40]
                self.root.after(0, lambda i=iid, e=err:
                                self._tree_status(i, f"Error: {e}"))

            overall = int((idx + 1) / total * 100)
            self.root.after(0, lambda o=overall: self._op_bar.configure(value=o))
            self.root.after(0, lambda o=overall: self._op_pct.configure(text=f"{o} %"))

        # Finished
        self._log("=" * 60)
        self._log(f"All done!  {ok} succeeded | {fail} failed")
        self._log("=" * 60)

        self.root.after(0, lambda: self._fp_label.configure(
            text="Current file: -- done --"))

        self.root.after(0, lambda: messagebox.showinfo(
            "Complete",
            f"Splitting complete!\n\n"
            f"Succeeded:  {ok}\nFailed:  {fail}",
            parent=self.root,
        ))

        self.is_running = False
        self.root.after(0, lambda: self._run_btn.configure(state="normal"))

    # ── Helpers ───────────────────────────────────────────────────────────
    def _tree_status(self, iid: str, status: str) -> None:
        try:
            vals = self._tree.item(iid, "values")
            if vals:
                self._tree.item(iid, values=(vals[0], vals[1], status))
        except Exception:
            pass

    @staticmethod
    def _fmt_size(n: int) -> str:
        if n < 1024:
            return f"{n} B"
        if n < 1024 ** 2:
            return f"{n / 1024:.1f} KB"
        if n < 1024 ** 3:
            return f"{n / 1024**2:.1f} MB"
        return f"{n / 1024**3:.2f} GB"

    def _log(self, msg: str) -> None:
        def _do():
            self._log_text.configure(state="normal")
            self._log_text.insert("end", msg + "\n")
            self._log_text.see("end")
            self._log_text.configure(state="disabled")
        self.root.after(0, _do)


# ═══════════════════════════════════════════════════════════════════════════
# Entry point
# ═══════════════════════════════════════════════════════════════════════════
def main() -> None:
    root = None

    # Prefer TkinterDnD root if available (native OS drag-and-drop)
    if HAS_DND:
        try:
            root = TkinterDnD.Tk()
        except Exception:
            root = None

    if root is None:
        root = tk.Tk()

    DatasetSplitterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
