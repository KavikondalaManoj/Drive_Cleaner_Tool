import os
import shutil
import pandas as pd
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk


# ─────────────────────────────────────────────
#  THEME
# ─────────────────────────────────────────────
BG        = "#0d1117"
PANEL     = "#161b22"
BORDER    = "#30363d"
ACCENT    = "#58a6ff"
ACCENT2   = "#3fb950"
WARN      = "#f0883e"
DANGER    = "#f85149"
RESTORE_C = "#d2a8ff"
TEXT      = "#e6edf3"
SUBTEXT   = "#8b949e"
FONT_MONO  = ("Consolas", 10)
FONT_LABEL = ("Segoe UI", 10)
FONT_SMALL = ("Segoe UI", 9)


# ─────────────────────────────────────────────
#  INDEX BUILDER
# ─────────────────────────────────────────────
def build_index(root_path: str, stop_flag=None, progress_cb=None) -> dict:
    """
    Walk root_path once and return {folder_name: full_path}.
    stop_flag is a callable returning True when user hits STOP.
    """
    index = {}
    count = 0
    for root_dir, dirs, _ in os.walk(root_path, topdown=True):
        if stop_flag and stop_flag():
            break
        for d in dirs:
            index[d] = os.path.join(root_dir, d)
            count += 1
            if progress_cb and count % 500 == 0:
                progress_cb(count)
    return index


# ─────────────────────────────────────────────
#  FUZZY MATCH HELPER
#   Tries exact ts match first, falls back to date-only match.
# ─────────────────────────────────────────────
def fuzzy_find(index: dict, ts_prefix: str, timestamp: str, stop_flag=None):
    """Return (folder_name, full_path) or (None, None)."""
    # Pass 1 – full timestamp match
    for name, path in index.items():
        if stop_flag and stop_flag():
            return None, None
        if name.startswith(ts_prefix) and name.endswith(timestamp):
            return name, path
    # Pass 2 – date-only fallback (first 10 chars of timestamp = YYYY-MM-DD)
    date_part = timestamp[:10] if len(timestamp) >= 10 else timestamp
    for name, path in index.items():
        if stop_flag and stop_flag():
            return None, None
        if name.startswith(ts_prefix) and date_part in name:
            return name, path
    return None, None


# ─────────────────────────────────────────────
#  MAIN APP
# ─────────────────────────────────────────────
class DriveCleanerApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Drive Cleaner — Fuzzy Match + Restore Edition")
        self.root.configure(bg=BG)
        self.root.minsize(980, 720)

        self.stop_requested  = False
        self._stats          = {"found": 0, "not_found": 0, "errors": 0}
        self._fwd_index      = {}   # index built on Source Drive (forward)
        self._rst_index      = {}   # index built on Destination (restore)
        self._results        = []
        self._executor       = None

        script_dir = os.path.dirname(os.path.abspath(__file__))
        self.default_file = ""
        for name in ("input.csv", "input.xlsx", "input.xls"):
            p = os.path.join(script_dir, name)
            if os.path.exists(p):
                self.default_file = p
                break

        self._build_ui()

    # ──────────────────────────────────────────
    #  UI
    # ──────────────────────────────────────────
    def _build_ui(self):
        root = self.root

        # Title bar
        tbar = tk.Frame(root, bg=BG, pady=14)
        tbar.pack(fill="x", padx=20)
        tk.Label(tbar, text="⬡  DRIVE CLEANER",
                 font=("Segoe UI", 18, "bold"), bg=BG, fg=ACCENT).pack(side="left")
        self.mode_badge = tk.Label(tbar, text="  COPY MODE  ",
                                   font=("Segoe UI", 9, "bold"),
                                   bg=ACCENT2, fg=BG, padx=8, pady=3)
        self.mode_badge.pack(side="left", padx=12)
        self.clock_lbl = tk.Label(tbar, text="", font=FONT_SMALL, bg=BG, fg=SUBTEXT)
        self.clock_lbl.pack(side="right")
        self._tick_clock()

        tk.Frame(root, bg=BORDER, height=1).pack(fill="x", padx=20)

        # Main layout
        content = tk.Frame(root, bg=BG)
        content.pack(fill="both", expand=True, padx=20, pady=10)

        left = tk.Frame(content, bg=PANEL,
                        highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))

        tk.Label(left, text="CONFIGURATION", font=("Segoe UI", 9, "bold"),
                 bg=PANEL, fg=SUBTEXT).pack(anchor="w", padx=16, pady=(12, 4))

        self.entry_file   = self._path_row(left, "Input File (Excel / CSV)",
                                           self.default_file, self._browse_file, quick=True)
        self.entry_source = self._path_row(left, "Source Drive  (forward: scan here)",
                                           "", self._browse_source)
        self.entry_dest   = self._path_row(left, "Destination   (restore: scan here)",
                                           "", self._browse_dest)

        # Mode radios
        op_frame = tk.Frame(left, bg=PANEL)
        op_frame.pack(fill="x", padx=16, pady=(12, 4))
        tk.Label(op_frame, text="Operation Mode", font=FONT_LABEL,
                 bg=PANEL, fg=SUBTEXT).pack(anchor="w")
        radio_row = tk.Frame(op_frame, bg=PANEL)
        radio_row.pack(anchor="w", pady=4)
        self.var_mode = tk.StringVar(value="copy")
        for val, lbl, color in [
            ("copy",    "⧉  Copy",    ACCENT),
            ("move",    "↗  Move",    WARN),
            ("restore", "↩  Restore", RESTORE_C),
        ]:
            tk.Radiobutton(
                radio_row, text=lbl, variable=self.var_mode, value=val,
                bg=PANEL, fg=color, selectcolor=BG,
                activebackground=PANEL, activeforeground=color,
                font=FONT_LABEL, command=self._on_mode_change
            ).pack(side="left", padx=(0, 16))

        # Restore hint (visible only in restore mode)
        self.restore_hint = tk.Label(
            left,
            text=(
                "ℹ  RESTORE MODE — Uses Col A + Col B to fuzzy-find folders in the SOURCE DRIVE.\n"
                "   Destination path is read from Col C in the Excel (set by the forward run).\n"
                "   Each folder is moved from Source Drive → exact path in Col C.\n"
                "   Source Drive = where folders currently live (will be scanned/indexed).\n"
                "   Destination field is NOT used — path comes from Col C per row.\n"
                "   Col D ← RESTORED / NOT FOUND / SKIPPED / ERROR"
            ),
            font=FONT_SMALL, bg="#1a1030", fg=RESTORE_C,
            justify="left", padx=10, pady=8
        )

        # Workers
        wr = tk.Frame(left, bg=PANEL)
        wr.pack(fill="x", padx=16, pady=4)
        tk.Label(wr, text="Worker Threads", font=FONT_LABEL,
                 bg=PANEL, fg=SUBTEXT).pack(side="left")
        self.spin_workers = tk.Spinbox(
            wr, from_=1, to=32, width=5, font=FONT_LABEL,
            bg=BG, fg=TEXT, buttonbackground=BORDER,
            insertbackground=TEXT, relief="flat"
        )
        self.spin_workers.delete(0, "end")
        self.spin_workers.insert(0, "8")
        self.spin_workers.pack(side="left", padx=8)

        # Buttons
        bf = tk.Frame(left, bg=PANEL)
        bf.pack(fill="x", padx=16, pady=14)

        self.btn_idx_fwd = self._btn(bf, "⟳  Index Source",  ACCENT,    self._index_source,   w=16)
        self.btn_idx_rst = self._btn(bf, "⟳  Index Dest",    "#6e7681", self._index_dest,     w=14)
        self.btn_run     = self._btn(bf, "▶  START",          ACCENT2,   self._start_process,  w=12)
        self.btn_restore = self._btn(bf, "↩  RESTORE NOW",   RESTORE_C, self._start_restore,  w=16)
        self.btn_stop    = self._btn(bf, "■  STOP",           DANGER,    self._stop_process,   w=10, state="disabled")
        self.btn_export  = self._btn(bf, "↓  Export CSV",     "#8957e5", self._export_results, w=14)

        self.btn_idx_fwd.pack(side="left", padx=(0, 4))
        self.btn_idx_rst.pack(side="left", padx=(0, 4))
        self.btn_run.pack(side="left", padx=(0, 4))
        self.btn_stop.pack(side="left", padx=(0, 4))
        self.btn_export.pack(side="left")
        # btn_restore shown only in restore mode

        # Stats panel
        right = tk.Frame(content, bg=PANEL, width=210,
                         highlightbackground=BORDER, highlightthickness=1)
        right.pack(side="right", fill="y", padx=(8, 0))
        right.pack_propagate(False)

        tk.Label(right, text="LIVE STATS", font=("Segoe UI", 9, "bold"),
                 bg=PANEL, fg=SUBTEXT).pack(pady=(12, 8))

        self._stat_labels = {}
        for key, lbl, color in [
            ("found",       "✔ Matched / Restored", ACCENT2),
            ("not_found",   "✘ Not Found",           WARN),
            ("errors",      "⚠ Errors",              DANGER),
            ("elapsed",     "⏱ Elapsed",             ACCENT),
            ("idx_src",     "⬡ Source Index",        SUBTEXT),
            ("idx_dst",     "⬡ Dest Index",          SUBTEXT),
        ]:
            f = tk.Frame(right, bg=PANEL)
            f.pack(fill="x", padx=12, pady=3)
            tk.Label(f, text=lbl, font=FONT_SMALL, bg=PANEL, fg=SUBTEXT).pack(anchor="w")
            v = tk.Label(f, text="–", font=("Segoe UI", 13, "bold"), bg=PANEL, fg=color)
            v.pack(anchor="w")
            self._stat_labels[key] = v

        # Progress
        pb_frame = tk.Frame(root, bg=BG)
        pb_frame.pack(fill="x", padx=20, pady=(0, 4))
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Fwd.Horizontal.TProgressbar",
                        troughcolor=PANEL, background=ACCENT2,
                        bordercolor=BORDER, lightcolor=ACCENT2, darkcolor=ACCENT2)
        style.configure("Rst.Horizontal.TProgressbar",
                        troughcolor=PANEL, background=RESTORE_C,
                        bordercolor=BORDER, lightcolor=RESTORE_C, darkcolor=RESTORE_C)
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            pb_frame, variable=self.progress_var,
            maximum=100, style="Fwd.Horizontal.TProgressbar"
        )
        self.progress_bar.pack(fill="x", pady=2)
        self.progress_lbl = tk.Label(pb_frame, text="Ready",
                                     font=FONT_SMALL, bg=BG, fg=SUBTEXT)
        self.progress_lbl.pack(anchor="w")

        # Log
        log_frame = tk.Frame(root, bg=BG)
        log_frame.pack(fill="both", expand=True, padx=20, pady=(0, 14))
        lhdr = tk.Frame(log_frame, bg=BG)
        lhdr.pack(fill="x")
        tk.Label(lhdr, text="OUTPUT LOG", font=("Segoe UI", 9, "bold"),
                 bg=BG, fg=SUBTEXT).pack(side="left")
        tk.Button(lhdr, text="Clear", font=FONT_SMALL, bg=PANEL, fg=SUBTEXT,
                  relief="flat", bd=0,
                  command=lambda: self.log_window.delete(1.0, tk.END)).pack(side="right")
        self.log_window = scrolledtext.ScrolledText(
            log_frame, bg="#010409", fg="#c9d1d9", font=FONT_MONO, relief="flat",
            insertbackground=ACCENT, selectbackground=ACCENT,
            highlightbackground=BORDER, highlightthickness=1
        )
        self.log_window.pack(fill="both", expand=True, pady=(4, 0))
        for tag, fg in [("SUCCESS", ACCENT2), ("ERROR", DANGER), ("WARN", WARN),
                        ("INFO", ACCENT), ("DIM", SUBTEXT), ("RESTORE", RESTORE_C)]:
            self.log_window.tag_config(tag, foreground=fg)

        self.status_var = tk.StringVar(value="Ready.")
        tk.Label(root, textvariable=self.status_var, font=FONT_SMALL,
                 bg=BG, fg=SUBTEXT, anchor="w").pack(fill="x", padx=20, pady=(0, 6))

    # ──────────────────────────────────────────
    #  MODE SWITCH
    # ──────────────────────────────────────────
    def _on_mode_change(self):
        mode = self.var_mode.get()
        if mode == "restore":
            self.mode_badge.config(text="  RESTORE MODE  ", bg=RESTORE_C, fg=BG)
            self.restore_hint.pack(fill="x", padx=16, pady=(0, 8))
            self.btn_restore.pack(side="left", padx=(4, 0))
            self.btn_run.pack_forget()
            self.btn_idx_rst.pack_forget()   # dest index not needed in restore
            self.progress_bar.config(style="Rst.Horizontal.TProgressbar")
        else:
            badge_txt = "  COPY MODE  " if mode == "copy" else "  MOVE MODE  "
            badge_col = ACCENT2 if mode == "copy" else WARN
            self.mode_badge.config(text=badge_txt, bg=badge_col, fg=BG)
            self.restore_hint.pack_forget()
            self.btn_restore.pack_forget()
            if not self.btn_run.winfo_ismapped():
                self.btn_run.pack(side="left", padx=(0, 4))
            if not self.btn_idx_rst.winfo_ismapped():
                self.btn_idx_rst.pack(side="left", padx=(0, 4))
            self.progress_bar.config(style="Fwd.Horizontal.TProgressbar")

    # ──────────────────────────────────────────
    #  HELPERS
    # ──────────────────────────────────────────
    def _path_row(self, parent, label, default, cmd, quick=False):
        f = tk.Frame(parent, bg=PANEL)
        f.pack(fill="x", padx=16, pady=(8, 0))
        tk.Label(f, text=label, font=FONT_LABEL, bg=PANEL, fg=SUBTEXT).pack(anchor="w")
        row = tk.Frame(f, bg=PANEL)
        row.pack(fill="x")
        e = tk.Entry(row, font=FONT_SMALL, bg=BG, fg=TEXT, relief="flat",
                     insertbackground=ACCENT, highlightbackground=BORDER, highlightthickness=1)
        e.insert(0, default)
        e.pack(side="left", fill="x", expand=True, ipady=5)
        self._btn(row, "…", BORDER, cmd, w=3).pack(side="left", padx=(4, 0))
        if quick:
            self._btn(row, "Edit", "#3d4b5c", self._quick_edit, w=5).pack(side="left", padx=(4, 0))
        return e

    @staticmethod
    def _btn(parent, text, color, cmd, w=10, state="normal"):
        return tk.Button(parent, text=text, bg=color, fg="white",
                         font=FONT_LABEL, relief="flat", width=w,
                         activebackground=color, activeforeground="white",
                         cursor="hand2", command=cmd, state=state, padx=6, pady=4)

    def _tick_clock(self):
        self.clock_lbl.config(text=datetime.now().strftime("%Y-%m-%d  %H:%M:%S"))
        self.root.after(1000, self._tick_clock)

    def log(self, msg: str, tag: str = ""):
        self.root.after(0, lambda: (
            self.log_window.insert(tk.END, msg + "\n", tag),
            self.log_window.see(tk.END)
        ))

    def _set_status(self, msg):
        self.root.after(0, lambda: self.status_var.set(msg))

    def _set_stat(self, key, val):
        self.root.after(0, lambda: self._stat_labels[key].config(text=str(val)))

    def _set_progress(self, pct, lbl=""):
        def _do():
            self.progress_var.set(pct)
            if lbl:
                self.progress_lbl.config(text=lbl)
        self.root.after(0, _do)

    def _browse_file(self):
        p = filedialog.askopenfilename(filetypes=[("Data Files", "*.csv *.xlsx *.xls")])
        if p:
            self.entry_file.delete(0, tk.END)
            self.entry_file.insert(0, p)

    def _browse_source(self):
        p = filedialog.askdirectory()
        if p:
            self.entry_source.delete(0, tk.END)
            self.entry_source.insert(0, p)

    def _browse_dest(self):
        p = filedialog.askdirectory()
        if p:
            self.entry_dest.delete(0, tk.END)
            self.entry_dest.insert(0, p)

    def _quick_edit(self):
        p = self.entry_file.get().strip()
        if os.path.exists(p):
            os.startfile(p)
        else:
            messagebox.showerror("Error", "Input file not found.")

    def _stop_process(self):
        self.stop_requested = True
        if self._executor:
            self._executor.shutdown(wait=False, cancel_futures=True)
        self.log("⚠  STOP requested — halting after current tasks...", "WARN")
        self._set_status("Stopping…")

    # ──────────────────────────────────────────
    #  INDEX BUILDERS  (two separate indexes)
    # ──────────────────────────────────────────
    def _index_source(self):
        path = self.entry_source.get().strip()
        if not path or not os.path.isdir(path):
            messagebox.showerror("Error", "Source Drive path is invalid.")
            return
        self._toggle_ui(running=True)
        threading.Thread(target=self._run_index,
                         args=(path, "fwd_index", "idx_src", "Source"),
                         daemon=True).start()

    def _index_dest(self):
        path = self.entry_dest.get().strip()
        if not path or not os.path.isdir(path):
            messagebox.showerror("Error", "Destination path is invalid.")
            return
        self._toggle_ui(running=True)
        threading.Thread(target=self._run_index,
                         args=(path, "rst_index", "idx_dst", "Destination"),
                         daemon=True).start()

    def _run_index(self, path, attr, stat_key, label):
        t0 = time.time()
        try:
            self.log(f"⟳  Building {label} index: {path}", "INFO")
            def prog(n):
                self._set_status(f"Indexing {label}… {n:,} folders")
                self._set_stat(stat_key, f"{n:,}")
            idx = build_index(path, stop_flag=lambda: self.stop_requested, progress_cb=prog)
            setattr(self, f"_{attr}", idx)
            n = len(idx)
            elapsed = time.time() - t0
            self.log(f"✔  {label} index: {n:,} folders in {elapsed:.1f}s", "SUCCESS")
            self._set_stat(stat_key, f"{n:,}")
            self._set_status(f"{label} index ready — {n:,} folders.")
        except Exception as e:
            self.log(f"⚠  Index error ({label}): {e}", "ERROR")
        finally:
            self.root.after(0, lambda: self._toggle_ui(running=False))

    # ──────────────────────────────────────────
    #  LOAD INPUT FILE
    # ──────────────────────────────────────────
    def _load_df(self, input_path: str):
        try:
            if input_path.lower().endswith(".csv"):
                df = pd.read_csv(input_path, header=None, dtype=str)
            else:
                df = pd.read_excel(input_path, header=None, dtype=str)
        except Exception as e:
            self.log(f"⚠  Cannot read input file: {e}", "ERROR")
            return None
        for col in range(8):
            if col not in df.columns:
                df[col] = ""
        return df.fillna("")

    def _parse_tasks(self, df) -> list:
        """Read Col A (ts_id) and Col B (timestamp/report_name) → task list."""
        tasks = []
        for idx, row in df.iterrows():
            col_a = str(row[0]).strip()
            col_b = str(row[1]).strip()
            if not col_a or not col_b:
                continue
            timestamp = col_b.replace("Report_", "").strip()
            parts = col_a.split("_")
            ts_prefix = f"{parts[0]}_{parts[1]}" if len(parts) > 1 else col_a
            tasks.append({
                "idx":       idx,
                "col_a":     col_a,
                "timestamp": timestamp,
                "ts_prefix": ts_prefix,
            })
        return tasks

    # ──────────────────────────────────────────
    #  FORWARD PROCESS  (copy / move)
    #  Source Drive → Destination
    # ──────────────────────────────────────────
    def _start_process(self):
        ip  = self.entry_file.get().strip()
        src = self.entry_source.get().strip()
        dst = self.entry_dest.get().strip()
        errs = []
        if not ip  or not os.path.exists(ip):  errs.append("Input file not found.")
        if not src or not os.path.isdir(src):   errs.append("Source Drive path invalid.")
        if not dst or not os.path.isdir(dst):   errs.append("Destination path invalid.")
        if errs:
            messagebox.showerror("Validation Error", "\n".join(errs))
            return
        if not self._fwd_index:
            if messagebox.askyesno("Index Missing",
                    "Source Drive index not built. Build it now?"):
                self._index_source()
            return
        self._reset_run()
        self._toggle_ui(running=True)
        threading.Thread(
            target=self._run_forward,
            args=(ip, src, dst, self.var_mode.get()),
            daemon=True
        ).start()

    def _run_forward(self, input_path, src_root, dst_root, mode):
        t0 = time.time()
        try:
            df = self._load_df(input_path)
            if df is None: return
            tasks = self._parse_tasks(df)
            total = len(tasks)
            self.log(f"⟳  {mode.upper()} — {total} tasks | index: {len(self._fwd_index):,} folders", "INFO")
            self._set_progress(0, f"0 / {total}")
            workers = max(1, min(32, int(self.spin_workers.get() or 8)))
            done = 0

            with ThreadPoolExecutor(max_workers=workers) as ex:
                self._executor = ex
                fmap = {
                    ex.submit(
                        self._do_forward,
                        t, src_root, dst_root, mode
                    ): t for t in tasks
                }
                for future in as_completed(fmap):
                    if self.stop_requested: break
                    t = fmap[future]
                    r = self._safe_result(future, t)
                    # Write Col C = source path found, Col D = status
                    df.at[r["idx"], 2] = r.get("found_path", "")
                    df.at[r["idx"], 3] = r["status"]
                    self._log_and_count(r, ok_statuses={"MOVED", "COPIED"})
                    self._results.append(r)
                    done += 1
                    self._tick(done, total, t0)

            self._save(df, input_path, "updated")
            self._finish(t0)
        except Exception as e:
            self.log(f"CRITICAL ERROR: {e}", "ERROR")
        finally:
            self.root.after(0, lambda: self._toggle_ui(running=False))

    def _do_forward(self, task, src_root, dst_root, mode) -> dict:
        if self.stop_requested:
            return {**task, "status": "SKIPPED", "found_path": "",
                    "message": "Stopped by user"}

        fname, fpath = fuzzy_find(
            self._fwd_index, task["ts_prefix"], task["timestamp"],
            stop_flag=lambda: self.stop_requested
        )

        if not fpath:
            return {**task, "status": "NOT FOUND", "found_path": "",
                    "message": f"No match for prefix='{task['ts_prefix']}' ts='{task['timestamp']}'"}

        if not os.path.exists(fpath):
            return {**task, "status": "STALE", "found_path": fpath,
                    "message": f"Indexed path gone: {fpath}"}

        dest_path = os.path.join(dst_root, fname)
        try:
            if mode == "copy":
                if os.path.exists(dest_path):
                    return {**task, "status": "SKIPPED", "found_path": fpath,
                            "message": f"Destination already exists: {dest_path}"}
                shutil.copytree(fpath, dest_path)
                status = "COPIED"
            else:
                os.makedirs(dst_root, exist_ok=True)
                shutil.move(fpath, dest_path)
                self._fwd_index.pop(fname, None)
                status = "MOVED"
            return {**task, "status": status, "found_path": fpath,
                    "message": f"{status}: '{fname}'  →  {dst_root}"}
        except FileExistsError:
            return {**task, "status": "SKIPPED", "found_path": fpath,
                    "message": f"Destination exists (concurrent): {dest_path}"}
        except PermissionError as e:
            return {**task, "status": "ERROR", "found_path": fpath,
                    "message": f"Permission denied: {e}"}
        except Exception as e:
            return {**task, "status": "ERROR", "found_path": fpath, "message": str(e)}

    # ──────────────────────────────────────────
    #  ★  RESTORE PROCESS  ★
    #
    #  Logic:
    #   • Find the folder by scanning SOURCE DRIVE index (Col A + Col B fuzzy match).
    #   • The destination path comes directly from Col C in the Excel
    #     (written by the forward run — the original source path).
    #   • Move folder from Source Drive → Col C path.
    #   • Destination field in UI and "_rst_index" are NOT used.
    #
    #  Col C = original source path  (read from Excel — move TO here)
    #  Col D ← RESTORED / NOT FOUND / SKIPPED / ERROR  (written by restore)
    # ──────────────────────────────────────────
    def _start_restore(self):
        ip  = self.entry_file.get().strip()
        src = self.entry_source.get().strip()   # drive to SCAN for folders

        errs = []
        if not ip  or not os.path.exists(ip):  errs.append("Input file not found.")
        if not src or not os.path.isdir(src):   errs.append("Source Drive path invalid.")
        if errs:
            messagebox.showerror("Validation Error", "\n".join(errs))
            return

        if not self._fwd_index:
            if messagebox.askyesno("Source Index Missing",
                    "Source Drive index not built.\nBuild it now? (recommended)"):
                self._index_source()
            return

        if not messagebox.askyesno(
            "Confirm Restore",
            f"RESTORE will:\n"
            f"  1. Find each folder in SOURCE DRIVE:\n     {src}\n"
            f"     (matched via Col A + Col B fuzzy search)\n\n"
            f"  2. Move it back to the path recorded in Col C of the Excel\n"
            f"     (the original source path from the forward run)\n\n"
            f"Continue?"
        ):
            return

        self._reset_run()
        self._toggle_ui(running=True)
        threading.Thread(
            target=self._run_restore,
            args=(ip, src),
            daemon=True
        ).start()

    def _run_restore(self, input_path: str, src_root: str):
        t0 = time.time()
        try:
            self.log("↩  RESTORE MODE STARTED", "RESTORE")
            self.log(f"   Input file    : {os.path.basename(input_path)}", "RESTORE")
            self.log(f"   Scan source   : {src_root}", "RESTORE")
            self.log(f"   Source index  : {len(self._fwd_index):,} folders", "RESTORE")
            self.log(f"   Dest path     : read from Col C in Excel (per row)", "RESTORE")

            df = self._load_df(input_path)
            if df is None: return

            tasks = self._parse_tasks(df)

            # Attach Col C (original path) to each task
            restore_tasks = []
            skipped_no_colc = 0
            for t in tasks:
                orig_path = str(df.at[t["idx"], 2]).strip()
                if not orig_path:
                    skipped_no_colc += 1
                    self.log(f"  [SKIP       ] Row {t['idx']+1}: Col C is empty — "
                             f"run the forward process first to populate it.", "WARN")
                    df.at[t["idx"], 3] = "SKIPPED-NO-PATH"
                    continue
                restore_tasks.append({**t, "orig_path": orig_path})

            total = len(restore_tasks)
            if skipped_no_colc:
                self.log(f"⚠  {skipped_no_colc} rows skipped — Col C empty. "
                         f"Run the forward process first.", "WARN")
            if total == 0:
                self.log("⚠  No rows have a path in Col C. Nothing to restore.", "WARN")
                self._save(df, input_path, "restored")
                return

            self.log(f"⟳  Restoring {total} items ...", "RESTORE")
            self._set_progress(0, f"0 / {total}")
            workers = max(1, min(32, int(self.spin_workers.get() or 8)))
            done = 0

            with ThreadPoolExecutor(max_workers=workers) as ex:
                self._executor = ex
                fmap = {
                    ex.submit(self._do_restore, t, src_root): t
                    for t in restore_tasks
                }
                for future in as_completed(fmap):
                    if self.stop_requested: break
                    t = fmap[future]
                    r = self._safe_result(future, t)
                    # Col C already had the path; update Col D with status
                    df.at[r["idx"], 3] = r["status"]
                    self._log_and_count(r, ok_statuses={"RESTORED"})
                    self._results.append(r)
                    done += 1
                    self._tick(done, total, t0)

            self._save(df, input_path, "restored")
            self._finish(t0, label="Restore")
        except Exception as e:
            self.log(f"CRITICAL ERROR: {e}", "ERROR")
        finally:
            self.root.after(0, lambda: self._toggle_ui(running=False))

    def _do_restore(self, task, src_root: str) -> dict:
        """
        1. Fuzzy-find the folder in the Source Drive index (fwd_index).
        2. Move it to the exact path stored in task["orig_path"] (from Col C).
        """
        if self.stop_requested:
            return {**task, "status": "SKIPPED", "restored_to": "",
                    "message": "Stopped by user"}

        orig_path   = task["orig_path"]            # full target path from Col C
        target_dir  = os.path.dirname(orig_path)   # parent folder to move into
        folder_name = os.path.basename(orig_path)  # just the folder name

        # ── Find the folder in the Source Drive ──────────────────
        fname, fpath = fuzzy_find(
            self._fwd_index, task["ts_prefix"], task["timestamp"],
            stop_flag=lambda: self.stop_requested
        )

        if not fpath:
            return {**task, "status": "NOT FOUND", "restored_to": "",
                    "message": f"Not found in Source Drive — "
                               f"prefix='{task['ts_prefix']}' ts='{task['timestamp']}'"}

        if not os.path.exists(fpath):
            return {**task, "status": "STALE", "restored_to": "",
                    "message": f"Source path gone (stale index): {fpath}"}

        # ── Target = exactly Col C path ───────────────────────────
        target = orig_path

        # Already there?
        if os.path.exists(target):
            return {**task, "status": "SKIPPED", "restored_to": target,
                    "message": f"Already exists at target: {target}"}

        # Create parent dirs if missing
        try:
            os.makedirs(target_dir, exist_ok=True)
        except Exception as e:
            return {**task, "status": "ERROR", "restored_to": "",
                    "message": f"Cannot create target parent '{target_dir}': {e}"}

        # Move
        try:
            shutil.move(fpath, target)
            self._fwd_index.pop(fname, None)   # remove from index to avoid duplicate matches
            return {**task, "status": "RESTORED", "restored_to": target,
                    "message": f"RESTORED: '{fname}'  →  {target_dir}"}
        except PermissionError as e:
            return {**task, "status": "ERROR", "restored_to": "",
                    "message": f"Permission denied: {e}"}
        except Exception as e:
            return {**task, "status": "ERROR", "restored_to": "", "message": str(e)}

    # ──────────────────────────────────────────
    #  SHARED UTILITIES
    # ──────────────────────────────────────────
    def _safe_result(self, future, task):
        try:
            return future.result()
        except Exception as e:
            return {**task, "status": "ERROR", "message": str(e)}

    def _log_and_count(self, r, ok_statuses: set):
        status = r["status"]
        tag = "SUCCESS" if status in ok_statuses else \
              "ERROR"   if status == "ERROR"      else "WARN"
        self.log(f"  [{status:10}] {r['message']}", tag)
        if status in ok_statuses:
            self._stats["found"] += 1
        elif status == "ERROR":
            self._stats["errors"] += 1
        else:
            self._stats["not_found"] += 1

    def _tick(self, done, total, t0):
        pct = done / total * 100
        elapsed = time.time() - t0
        self._set_progress(pct, f"{done} / {total}  —  {elapsed:.0f}s elapsed")
        self._set_stat("found",     self._stats["found"])
        self._set_stat("not_found", self._stats["not_found"])
        self._set_stat("errors",    self._stats["errors"])
        self._set_stat("elapsed",   f"{elapsed:.0f}s")

    def _save(self, df, original_path, suffix):
        try:
            ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
            base = os.path.splitext(original_path)[0]
            ext  = os.path.splitext(original_path)[1].lower()
            out  = f"{base}_{suffix}_{ts}{ext}"
            if ext == ".csv":
                df.to_csv(out, index=False, header=False)
            else:
                df.to_excel(out, index=False, header=False)
            self.log(f"💾  Saved: {os.path.basename(out)}", "INFO")
        except Exception as e:
            self.log(f"⚠  Could not save file: {e}", "WARN")

    def _finish(self, t0, label="Process"):
        elapsed = time.time() - t0
        self.log(f"\n{'─'*60}", "DIM")
        self.log(
            f"✔  {label} done in {elapsed:.1f}s  |  "
            f"OK: {self._stats['found']}  "
            f"Not found: {self._stats['not_found']}  "
            f"Errors: {self._stats['errors']}",
            "SUCCESS"
        )
        self._set_status(
            f"{label} finished — OK: {self._stats['found']}, "
            f"Not found: {self._stats['not_found']}, Errors: {self._stats['errors']}."
        )
        self._set_progress(100, "Complete")

    def _export_results(self):
        if not self._results:
            messagebox.showinfo("Export", "No results to export yet.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            initialfile=f"results_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        )
        if not path: return
        try:
            pd.DataFrame(self._results).to_csv(path, index=False)
            messagebox.showinfo("Export", f"Saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    def _reset_run(self):
        self.stop_requested = False
        self._stats   = {"found": 0, "not_found": 0, "errors": 0}
        self._results = []
        self.log_window.delete(1.0, tk.END)

    def _toggle_ui(self, running: bool):
        def _do():
            s = "disabled" if running else "normal"
            for b in (self.btn_run, self.btn_idx_fwd, self.btn_idx_rst,
                      self.btn_restore, self.btn_export):
                b.config(state=s)
            self.btn_stop.config(state="normal" if running else "disabled")
        self.root.after(0, _do)


# ─────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    root.geometry("990x800")
    app = DriveCleanerApp(root)
    root.mainloop()