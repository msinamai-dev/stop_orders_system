"""The form (tkinter - comes with Python on Windows).  Start it with:  python main.py"""
import tkinter as tk
from datetime import date
from tkinter import filedialog, messagebox, ttk

from .breakdown import make_all, make_breakdown
from .cli import KIND_NAMES, open_folder, parse_when, totals_line
from .dashboard import build_dashboard
from .engine import Ledger, fmt_date, fmt_n
from .exporter import export_updated

_FAILED = object()
COLORS = {"DONE": "#2E7D32", "GROWER NOT FOUND, RECHECK AND TRY AGAIN": "#C62828", "ALREADY CAPTURED": "#1565C0",
          "DUPLICATE": "#6A1B9A", "INVALID": "#C62828", "": "#455A64"}


class App(tk.Tk):
    def __init__(self, ledger):
        super().__init__()
        self.ledger = ledger
        self.title("Stop Orders - check and capture")
        self.geometry("980x720")
        self.minsize(900, 640)
        self.last_args = None            # the inputs of the last successful CHECK
        self._build()
        self._refresh_totals()
        self.e_cred.focus_set()

    # ------------------------------------------------------------------ layout
    def _build(self):
        pad = {"padx": 8, "pady": 4}
        form = ttk.LabelFrame(self, text=" Enter the stop order ")
        form.pack(fill="x", padx=12, pady=(12, 6))
        big = ("Segoe UI", 12)
        self.v_cred, self.v_grower, self.v_bales = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.v_date = tk.StringVar(value=date.today().strftime("%d-%m-%Y"))
        fields = [("Creditor number", self.v_cred), ("Grower number", self.v_grower),
                  ("Number of bales", self.v_bales), ("Date", self.v_date)]
        for i, (label, var) in enumerate(fields):
            ttk.Label(form, text=label, font=big).grid(row=0, column=i * 2, sticky="e", **pad)
            e = ttk.Entry(form, textvariable=var, width=14, font=big)
            e.grid(row=0, column=i * 2 + 1, sticky="w", **pad)
            e.bind("<Return>", lambda _e: self.on_check())
            var.trace_add("write", lambda *_: self._inputs_changed())
            if i == 0:
                self.e_cred = e
        btns = ttk.Frame(form)
        btns.grid(row=1, column=0, columnspan=8, sticky="w", padx=8, pady=(2, 8))
        self.b_check = ttk.Button(btns, text="CHECK", width=16, command=self.on_check)
        self.b_check.pack(side="left", padx=4)
        self.b_capture = ttk.Button(btns, text="CAPTURE & SAVE", width=18,
                                    command=self.on_capture, state="disabled")
        self.b_capture.pack(side="left", padx=4)
        ttk.Button(btns, text="Clear", width=10, command=self.on_clear).pack(side="left", padx=4)
        ttk.Button(btns, text="Undo last capture", command=self.on_undo).pack(side="left", padx=24)

        self.banner = tk.Label(self, text="Enter the creditor, grower and bales, then press CHECK",
                               font=("Segoe UI", 16, "bold"), fg="white", bg=COLORS[""], pady=10)
        self.banner.pack(fill="x", padx=12, pady=6)

        self.msg = tk.Text(self, height=6, wrap="word", font=("Segoe UI", 10), state="disabled",
                           bg="#FAFAFA", relief="flat")
        self.msg.pack(fill="x", padx=12)
        self.msg.tag_config("warn", foreground="#B26A00")

        cols = ("date", "channel", "coordinator", "delivered", "captured", "left")
        box = ttk.LabelFrame(self, text=" This grower, day by day (oldest first) ")
        box.pack(fill="both", expand=True, padx=12, pady=6)
        self.tree = ttk.Treeview(box, columns=cols, show="headings", height=8)
        for c, w, a in zip(cols, (110, 70, 300, 90, 90, 90), ("w", "center", "w", "e", "e", "e")):
            self.tree.heading(c, text=c.upper())
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("left", background="#FFC000")
        self.tree.tag_configure("done", background="#C6EFCE")
        self.tree.tag_configure("touched", background="#92D050")

        bottom = ttk.Frame(self)
        bottom.pack(fill="x", padx=12, pady=(2, 12))
        self.totals = ttk.Label(bottom, font=("Segoe UI", 10, "bold"))
        self.totals.pack(side="top", anchor="w")
        self.files_lbl = ttk.Label(bottom, font=("Segoe UI", 8), foreground="#555555", wraplength=940)
        self.files_lbl.pack(side="top", anchor="w", pady=(0, 6))
        row1 = ttk.Frame(bottom)
        row1.pack(fill="x", pady=2)
        row2 = ttk.Frame(bottom)
        row2.pack(fill="x", pady=2)
        for text, cmd in (("Export the 3 documents", self.on_export),
                          ("Build Excel dashboard", self.on_dashboard),
                          ("Breakdown for this creditor", self.on_breakdown),
                          ("Breakdowns for ALL creditors", self.on_breakdown_all)):
            ttk.Button(row1, text=text, command=cmd).pack(side="left", padx=4)
        for text, cmd in (("Add documents...", self.on_add),
                          ("Open data folder", lambda: open_folder(self.ledger.data_dir)),
                          ("Open output folder", lambda: open_folder(self.ledger.output_dir)),
                          ("Reload files", self.on_reload)):
            ttk.Button(row2, text=text, command=cmd).pack(side="left", padx=4)

    # ------------------------------------------------------------------ helpers
    def _args(self):
        return (self.v_cred.get().strip(), self.v_grower.get().strip(),
                self.v_bales.get().strip(), self.v_date.get().strip())

    def _inputs_changed(self):
        if self.last_args != self._args():
            self.b_capture.configure(state="disabled")

    def _refresh_totals(self):
        self.totals.configure(text=totals_line(self.ledger))
        self.files_lbl.configure(text="Using:  " + "   |   ".join(self.ledger.files_summary()[:3]))

    def _show(self, res, touched=()):
        self.banner.configure(text=res.headline or res.status, bg=COLORS.get(res.status, COLORS[""]))
        self.msg.configure(state="normal")
        self.msg.delete("1.0", "end")
        for line in res.lines:
            self.msg.insert("end", line + "\n")
        for w in res.warnings:
            self.msg.insert("end", "! " + w + "\n", "warn")
        self.msg.configure(state="disabled")
        self._fill_table(res.grower, touched)

    def _fill_table(self, grower, touched=()):
        self.tree.delete(*self.tree.get_children())
        for r in self.ledger.grower_summary(grower)["rows"]:
            left = max(r["delivered"] - r["captured"], 0.0)
            tag = "touched" if r["key"] in touched else ("left" if left > 0 else "done")
            self.tree.insert("", "end", tags=(tag,), values=(
                fmt_date(r["date"]), r["channel"], r["coordinator"],
                fmt_n(r["delivered"]), fmt_n(r["captured"]), fmt_n(left)))

    def _busy(self, on):
        self.configure(cursor="watch" if on else "")
        self.update_idletasks()

    # ------------------------------------------------------------------ actions
    def on_check(self):
        cred, grower, bales, when = self._args()
        try:
            res = self.ledger.check(cred, grower, bales, parse_when(when))
        except ValueError as exc:
            messagebox.showwarning("Date", str(exc))
            return
        self._show(res)
        if res.status == "DONE":
            self.last_args = self._args()
            self.b_capture.configure(state="normal")
        else:
            self.last_args = None
            self.b_capture.configure(state="disabled")

    def on_capture(self):
        if self.last_args != self._args():
            return
        cred, grower, bales, when = self._args()
        res = self.ledger.capture(cred, grower, bales, parse_when(when))
        touched = {a.key for a in res.allocations} if res.committed else ()
        self._show(res, touched)
        if res.committed:
            self.banner.configure(text=res.headline + "   (saved)")
        self.b_capture.configure(state="disabled")
        self.last_args = None
        self._refresh_totals()

    def on_clear(self):
        for v in (self.v_cred, self.v_grower, self.v_bales):
            v.set("")
        self.tree.delete(*self.tree.get_children())
        self.banner.configure(text="Enter the creditor, grower and bales, then press CHECK", bg=COLORS[""])
        self.msg.configure(state="normal")
        self.msg.delete("1.0", "end")
        self.msg.configure(state="disabled")
        self.e_cred.focus_set()

    def on_undo(self):
        gone = self.ledger.undo_last()
        if not gone:
            messagebox.showinfo("Undo", "Nothing to undo.")
            return
        messagebox.showinfo("Undo", f"Undone: grower {gone['grower']}, {gone['bales']} bales "
                                    f"({gone['entry_date']}).")
        self._refresh_totals()
        if self.v_grower.get().strip():
            self._fill_table(self.v_grower.get().strip())

    def _run(self, title, work):
        """Run `work()` with a busy cursor; show errors in a message box."""
        self._busy(True)
        try:
            return work()
        except PermissionError as exc:
            messagebox.showerror(title, f"A file is open in Excel - close it and try again.\n\n{exc}")
            return _FAILED
        except Exception as exc:
            messagebox.showerror(title, str(exc))
            return _FAILED
        finally:
            self._busy(False)

    def on_export(self):
        out = self._run("Export", lambda: export_updated(self.ledger))
        if out is _FAILED:
            return
        lines = []
        for label, path, changed, left in out:
            what = "highlighted yellow" if label == "STOP ORDERS" else "completed"
            lines.append(f"{path.name}\n   {changed} line(s) {what}, {left} with bales LEFT")
        notes = self.ledger.generation_notes()
        extra = ("\n\nMade from the stop orders:\n" + "\n".join(notes)) if notes else ""
        messagebox.showinfo("Export done", "\n".join(lines) + extra +
                            f"\n\nSaved in:\n{self.ledger.output_dir}\n(same file names as in the data folder)")

    def on_dashboard(self):
        path = self._run("Dashboard", lambda: build_dashboard(self.ledger))
        if path is not _FAILED:
            messagebox.showinfo("Dashboard", f"Saved:\n{path}")
            open_folder(self.ledger.output_dir)

    def on_breakdown(self):
        cred = self.v_cred.get().strip()
        if not cred:
            messagebox.showwarning("Breakdown", "Type the creditor number first.")
            return
        path = self._run("Breakdown", lambda: make_breakdown(self.ledger, cred))
        if path is not _FAILED:
            messagebox.showinfo("Breakdown", f"Saved:\n{path}")
            open_folder(path.parent)

    def on_breakdown_all(self):
        done = self._run("Breakdowns", lambda: make_all(self.ledger))
        if done is not _FAILED:
            messagebox.showinfo("Breakdowns", f"{len(done)} breakdown file(s) saved in:\n"
                                              f"{self.ledger.output_dir / 'breakdowns'}")
            open_folder(self.ledger.output_dir / "breakdowns")

    def on_add(self):
        files = filedialog.askopenfilenames(title="Choose the Excel document(s) to add",
                                            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
        if not files:
            return
        added = self._run("Add documents", lambda: self.ledger.add_documents(files))
        if added is _FAILED:
            return
        self._reload(prefix="\n".join(f"{n}: {KIND_NAMES[k]}" for n, k in added) + "\n\n")

    def on_reload(self):
        self._reload()

    def _reload(self, prefix=""):
        if self._run("Reload", self.ledger.reload) is _FAILED:
            return
        self._refresh_totals()
        note = ""
        if self.ledger.unmatched_entries:
            note = (f"\n\n! {self.ledger.unmatched_entries} saved capture(s) no longer match a line "
                    f"in these files.")
        notes = self.ledger.generation_notes()
        extra = ("\n\nMade from the stop orders:\n" + "\n".join(notes)) if notes else ""
        messagebox.showinfo("Files read again", prefix + "\n".join(self.ledger.files_summary()) + extra + note)


def run():
    try:
        ledger = Ledger()
    except Exception as exc:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Stop Orders", str(exc))
        return
    App(ledger).mainloop()
