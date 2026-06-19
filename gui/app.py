"""
Tkinter GUI for DocX Sanitizer.

Runs sanitization in a background thread so the UI stays responsive.
"""
import os
import queue
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk


class SanitizerApp:
    # Font sizes scaled to ~3-4× the typical 9-10 pt default
    _F_TITLE  = ("Helvetica", 19, "bold")
    _F_MAIN   = ("Helvetica", 14)
    _F_TIP    = ("Helvetica", 10)
    _F_STATUS = ("Helvetica", 11)
    _F_LOG    = ("Courier",   13)

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("DocX Sanitizer")
        self.root.geometry("1125x820")
        self.root.resizable(True, True)
        self._msg_queue: queue.Queue = queue.Queue()
        self._apply_styles()
        self._build_ui()
        self._poll_queue()

    def _apply_styles(self) -> None:
        """Push large fonts into every ttk widget class via the style engine."""
        style = ttk.Style(self.root)
        # '.' is the root style — all ttk widgets inherit from it
        style.configure('.',               font=self._F_MAIN)
        style.configure('TLabel',          font=self._F_MAIN)
        style.configure('TButton',         font=self._F_MAIN, padding=10)
        style.configure('TRadiobutton',    font=self._F_MAIN)
        style.configure('TEntry',          font=self._F_MAIN, padding=6)
        style.configure('TProgressbar',    thickness=14)

    # ── UI construction ───────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        frm = ttk.Frame(self.root, padding=22)
        frm.grid(sticky="nsew")
        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(10, weight=1)   # log area expands

        # Title
        ttk.Label(frm, text="DocX Sanitizer",
                  font=self._F_TITLE).grid(
            row=0, column=0, columnspan=3, pady=(0, 18))

        # Input type
        self._input_type = tk.StringVar(value="file")
        radio_frame = ttk.Frame(frm)
        radio_frame.grid(row=1, column=0, columnspan=3, sticky="w", pady=6)
        ttk.Radiobutton(radio_frame, text="Single .docx file",
                        variable=self._input_type, value="file",
                        command=self._on_type_change).pack(side="left")
        ttk.Radiobutton(radio_frame, text="Folder (all .docx files, including subfolders)",
                        variable=self._input_type, value="folder",
                        command=self._on_type_change).pack(side="left", padx=28)

        # Input path
        self._input_label = tk.StringVar(value="Input file:")
        ttk.Label(frm, textvariable=self._input_label).grid(
            row=2, column=0, sticky="w", pady=10)
        self._input_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self._input_var,
                  font=self._F_MAIN).grid(
            row=2, column=1, sticky="ew", padx=10)
        ttk.Button(frm, text="Browse…",
                   command=self._browse_input).grid(row=2, column=2)

        # Output folder
        ttk.Label(frm, text="Output folder:").grid(
            row=3, column=0, sticky="w", pady=10)
        self._output_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self._output_var,
                  font=self._F_MAIN).grid(
            row=3, column=1, sticky="ew", padx=10)
        ttk.Button(frm, text="Browse…",
                   command=self._browse_output).grid(row=3, column=2)

        # Reference logo (optional)
        ttk.Label(frm, text="Logo reference\n(optional):").grid(
            row=4, column=0, sticky="w", pady=10)
        self._logo_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self._logo_var,
                  font=self._F_MAIN).grid(
            row=4, column=1, sticky="ew", padx=10)
        ttk.Button(frm, text="Browse…",
                   command=self._browse_logo).grid(row=4, column=2)

        ttk.Label(
            frm,
            text="Tip: supply the actual PitchBook logo image to improve detection accuracy.",
            foreground="grey",
            font=self._F_TIP,
        ).grid(row=5, column=0, columnspan=3, sticky="w", pady=(0, 6))

        ttk.Separator(frm).grid(row=6, column=0, columnspan=3, sticky="ew",
                                pady=14)

        # Run button
        self._run_btn = ttk.Button(frm, text="▶  Sanitize",
                                   command=self._start_sanitize)
        self._run_btn.grid(row=7, column=0, columnspan=3, ipady=14)

        # Progress bar
        self._progress = tk.DoubleVar(value=0.0)
        ttk.Progressbar(frm, variable=self._progress,
                        maximum=100).grid(row=8, column=0, columnspan=3,
                                          sticky="ew", pady=(14, 4))

        # Status label (below progress bar)
        self._status = tk.StringVar(value="Ready.")
        ttk.Label(frm, textvariable=self._status,
                  foreground="#444",
                  font=self._F_STATUS).grid(
            row=9, column=0, columnspan=3, sticky="e", pady=(0, 6))

        # Log area
        ttk.Label(frm, text="Log:",
                  font=self._F_MAIN).grid(row=9, column=0, columnspan=3,
                                           sticky="w")
        self._log = scrolledtext.ScrolledText(frm, height=10, state="disabled",
                                               wrap=tk.WORD, font=self._F_LOG)
        self._log.grid(row=10, column=0, columnspan=3, sticky="nsew")

    # ── Event handlers ────────────────────────────────────────────────────────

    def _on_type_change(self) -> None:
        if self._input_type.get() == "file":
            self._input_label.set("Input file:")
        else:
            self._input_label.set("Input folder:")

    def _browse_input(self) -> None:
        if self._input_type.get() == "file":
            path = filedialog.askopenfilename(
                title="Select DOCX file",
                filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")],
            )
        else:
            path = filedialog.askdirectory(title="Select folder containing DOCX files")
        if path:
            self._input_var.set(path)
            if not self._output_var.get():
                parent = str(Path(path).parent)
                self._output_var.set(os.path.join(parent, "sanitized_output"))

    def _browse_output(self) -> None:
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self._output_var.set(path)

    def _browse_logo(self) -> None:
        path = filedialog.askopenfilename(
            title="Select PitchBook logo reference image",
            filetypes=[
                ("Images", "*.png *.jpg *.jpeg *.bmp *.gif *.tiff"),
                ("All Files", "*.*"),
            ],
        )
        if path:
            self._logo_var.set(path)

    def _start_sanitize(self) -> None:
        in_path = self._input_var.get().strip()
        out_path = self._output_var.get().strip()
        if not in_path:
            messagebox.showerror("Missing input",
                                 "Please select an input file or folder.")
            return
        if not out_path:
            messagebox.showerror("Missing output",
                                 "Please select an output folder.")
            return
        self._run_btn.configure(state="disabled")
        self._progress.set(0)
        self._clear_log()
        t = threading.Thread(
            target=self._worker,
            args=(in_path, out_path, self._logo_var.get().strip()),
            daemon=True,
        )
        t.start()

    # ── Background worker ─────────────────────────────────────────────────────

    def _worker(self, in_path: str, out_path: str, logo_path: str) -> None:
        from sanitizer.core import sanitize_document
        from sanitizer.image_processing import load_reference_logos

        try:
            os.makedirs(out_path, exist_ok=True)

            ref_hashes: set = set()
            if logo_path and os.path.isfile(logo_path):
                ref_hashes = load_reference_logos([logo_path])
                self._q_log(f"Loaded reference logo: {logo_path}")

            if os.path.isfile(in_path):
                files = [Path(in_path)]
                in_base: Path | None = None
            elif os.path.isdir(in_path):
                in_base = Path(in_path)
                files = [
                    p for p in in_base.rglob("*.docx")
                    if not p.name.endswith("_Sanitized.docx")
                ]
            else:
                self._q_log(f"ERROR: path not found — {in_path}")
                return

            total = len(files)
            if total == 0:
                self._q_log("No .docx files found.")
                return

            self._q_log(f"Found {total} document(s). Starting…\n")
            ok = fail = 0

            for i, fpath in enumerate(files):
                if in_base is not None:
                    rel = fpath.relative_to(in_base)
                    dest = Path(out_path) / rel.parent / f"{fpath.stem}_Sanitized.docx"
                    dest.parent.mkdir(parents=True, exist_ok=True)
                else:
                    dest = Path(out_path) / f"{fpath.stem}_Sanitized.docx"
                self._q_status(f"[{i+1}/{total}] {fpath.name}")
                self._q_log(f"  Processing: {fpath.name}")
                try:
                    sanitize_document(str(fpath), str(dest), ref_hashes)
                    self._q_log(f"  ✓  Saved → {dest.name}")
                    ok += 1
                except Exception as exc:
                    self._q_log(f"  ✗  Error: {exc}")
                    fail += 1
                self._q_progress((i + 1) / total * 100)

            self._q_log(f"\nDone. {ok} succeeded, {fail} failed.")
            self._q_log(f"Output folder: {out_path}")
            self._q_status(f"Done — {ok} succeeded, {fail} failed.")

        except Exception as exc:
            self._q_log(f"\nFATAL: {exc}")
            self._q_status("Error — see log.")
        finally:
            self._msg_queue.put(("done", None))

    # ── Thread-safe queue helpers ─────────────────────────────────────────────

    def _q_log(self, msg: str):     self._msg_queue.put(("log",      msg))
    def _q_status(self, msg: str):  self._msg_queue.put(("status",   msg))
    def _q_progress(self, val: float): self._msg_queue.put(("progress", val))

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, val = self._msg_queue.get_nowait()
                if kind == "log":
                    self._append_log(val)
                elif kind == "status":
                    self._status.set(val)
                elif kind == "progress":
                    self._progress.set(val)
                elif kind == "done":
                    self._run_btn.configure(state="normal")
        except queue.Empty:
            pass
        self.root.after(80, self._poll_queue)

    def _append_log(self, msg: str) -> None:
        self._log.configure(state="normal")
        self._log.insert(tk.END, msg + "\n")
        self._log.see(tk.END)
        self._log.configure(state="disabled")

    def _clear_log(self) -> None:
        self._log.configure(state="normal")
        self._log.delete("1.0", tk.END)
        self._log.configure(state="disabled")
