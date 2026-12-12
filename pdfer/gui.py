"""A small window for converting PDFs: pick files, convert, open the result or its comparison report."""
from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
import warnings
from tkinter import filedialog, messagebox, ttk

warnings.filterwarnings("ignore")


class App:
    def __init__(self, root):
        self.root = root
        root.title("PDF to Word")
        root.geometry("760x520")
        root.minsize(620, 420)
        self.files: list[str] = []
        self.results: dict[str, dict] = {}
        self.q: queue.Queue = queue.Queue()
        self.busy = False

        top = ttk.Frame(root, padding=12)
        top.pack(fill="both", expand=True)

        row = ttk.Frame(top)
        row.pack(fill="x")
        ttk.Button(row, text="Add PDFs…", command=self.add).pack(side="left")
        ttk.Button(row, text="Clear", command=self.clear).pack(side="left", padx=(6, 0))
        self.out_var = tk.StringVar(value="")
        ttk.Label(row, text="Save to:").pack(side="left", padx=(18, 4))
        self.out_label = ttk.Label(row, text="same folder as each PDF", foreground="#555")
        self.out_label.pack(side="left")
        ttk.Button(row, text="Change…", command=self.pick_out).pack(side="left", padx=(6, 0))

        self.listbox = tk.Listbox(top, height=7, activestyle="none")
        self.listbox.pack(fill="x", pady=(10, 6))
        self.listbox.bind("<<ListboxSelect>>", lambda e: self.update_buttons())

        opts = ttk.Frame(top)
        opts.pack(fill="x")
        self.report_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="Write a side-by-side comparison report", variable=self.report_var).pack(side="left")
        self.convert_btn = ttk.Button(opts, text="Convert", command=self.convert)
        self.convert_btn.pack(side="right")

        self.progress = ttk.Progressbar(top, mode="indeterminate")
        self.progress.pack(fill="x", pady=(10, 6))

        self.log = tk.Text(top, height=12, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True)

        bottom = ttk.Frame(top)
        bottom.pack(fill="x", pady=(8, 0))
        self.open_doc_btn = ttk.Button(bottom, text="Open Word file", command=self.open_doc, state="disabled")
        self.open_doc_btn.pack(side="left")
        self.open_rep_btn = ttk.Button(bottom, text="Open comparison report", command=self.open_report, state="disabled")
        self.open_rep_btn.pack(side="left", padx=(6, 0))

        self.root.after(100, self.poll)

    # ---- file list
    def add(self):
        paths = filedialog.askopenfilenames(title="Choose PDF files", filetypes=[("PDF files", "*.pdf")])
        for p in paths:
            if p not in self.files:
                self.files.append(p)
                self.listbox.insert("end", os.path.basename(p))
        self.update_buttons()

    def clear(self):
        if self.busy:
            return
        self.files.clear()
        self.results.clear()
        self.listbox.delete(0, "end")
        self.update_buttons()

    def pick_out(self):
        d = filedialog.askdirectory(title="Save Word files to")
        if d:
            self.out_var.set(d)
            self.out_label.config(text=d)

    def selected(self):
        sel = self.listbox.curselection()
        if sel:
            return self.files[sel[0]]
        return self.files[-1] if self.files else None

    def update_buttons(self):
        f = self.selected()
        r = self.results.get(f) if f else None
        self.open_doc_btn.config(state="normal" if r and r.get("docx") else "disabled")
        self.open_rep_btn.config(state="normal" if r and r.get("report") else "disabled")
        self.convert_btn.config(state="disabled" if self.busy or not self.files else "normal")

    # ---- conversion
    def write(self, text):
        self.log.config(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def convert(self):
        if self.busy or not self.files:
            return
        self.busy = True
        self.progress.start(12)
        self.update_buttons()
        threading.Thread(target=self.worker, args=(list(self.files),), daemon=True).start()

    def worker(self, files):
        from .extract import PdfError
        from .pipeline import convert

        for f in files:
            out_dir = self.out_var.get() or os.path.dirname(f)
            out = os.path.join(out_dir, os.path.splitext(os.path.basename(f))[0] + ".docx")
            report = os.path.splitext(out)[0] + "_check" if self.report_var.get() else None
            try:
                s = convert(f, out, report_dir=report, log=lambda m: self.q.put(("log", m)))
                s["report"] = os.path.join(report, "report.html") if report else None
                self.q.put(("done", f, s))
            except PdfError as e:
                self.q.put(("log", f"Could not convert {os.path.basename(f)}: {e}"))
            except Exception as e:
                self.q.put(("log", f"Could not convert {os.path.basename(f)}: {e!r}"))
        self.q.put(("finished",))

    def poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] == "log":
                    self.write(msg[1])
                elif msg[0] == "done":
                    self.results[msg[1]] = msg[2]
                    self.update_buttons()
                elif msg[0] == "finished":
                    self.busy = False
                    self.progress.stop()
                    self.update_buttons()
                    self.write("All done.")
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    def open_doc(self):
        r = self.results.get(self.selected())
        if r:
            os.startfile(r["docx"])

    def open_report(self):
        r = self.results.get(self.selected())
        if r and r.get("report"):
            os.startfile(r["report"])


def main():
    root = tk.Tk()
    try:
        from .render import word_available
        if not word_available():
            messagebox.showwarning("Microsoft Word not found",
                                   "Microsoft Word is needed to check each conversion against the PDF. "
                                   "Without it, files are converted without that check.")
    except Exception:
        pass
    try:
        root.iconbitmap(os.path.join(os.path.dirname(os.path.abspath(__file__)), "pdfer.ico"))
    except Exception:
        pass
    app = App(root)
    # PDFs dropped onto the desktop icon arrive as arguments
    import sys
    for p in sys.argv[1:]:
        if p.lower().endswith(".pdf") and os.path.isfile(p) and p not in app.files:
            app.files.append(p)
            app.listbox.insert("end", os.path.basename(p))
    app.update_buttons()
    root.mainloop()


if __name__ == "__main__":
    main()
