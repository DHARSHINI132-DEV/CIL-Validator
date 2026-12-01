"""CIL Validator - desktop app.
Open the app -> folder picker appears -> validation -> <name>_validated.xlsx with a Validator tab."""
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import core

HERE = Path(__file__).resolve().parent
TEAL, DARK, BG, CARD, MUTED = "#1565D8", "#0E4BB0", "#F2F6FB", "#FFFFFF", "#667085"
FONT, FONT_B = ("Segoe UI", 10), ("Segoe UI", 10, "bold")
CHIPS = [("Errors", "Error", "#B42318", "#FDE2E1"),
         ("Warnings", "Warning", "#B54708", "#FFF1CC"),
         ("Info", "Info", "#175CD3", "#E3F0FB")]


def open_path(p):
    """Open a file or folder with the default app. Raises with a readable message if it cannot."""
    p = os.path.normpath(str(p))
    if not os.path.exists(p):
        raise FileNotFoundError(f"File not found:\n{p}")
    if sys.platform.startswith("win"):
        try:
            os.startfile(p)                  # noqa
        except OSError:
            # second method: let cmd.exe pick the default program
            subprocess.Popen(["cmd", "/c", "start", "", p], creationflags=0x08000000)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", p])
    else:
        subprocess.Popen(["xdg-open", p])


def make_button(parent, text, cmd, primary=True):
    bg, fg = (TEAL, "white") if primary else ("#E4EEFB", "#1F2937")
    hover = DARK if primary else "#CFDDF2"
    b = tk.Button(parent, text=text, command=cmd, bg=bg, fg=fg, activebackground=hover,
                  activeforeground=fg, relief="flat", bd=0, padx=18, pady=10, font=FONT_B, cursor="hand2")
    b.bind("<Enter>", lambda e: b.config(bg=hover) if str(b["state"]) != "disabled" else None)
    b.bind("<Leave>", lambda e: b.config(bg=bg))
    return b


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CIL Validator")
        self.geometry("540x680")
        self.minsize(540, 680)
        self.configure(bg=BG)
        self.q = queue.Queue()
        self.res = None
        self.folder = None
        self.unused = tk.BooleanVar(value=False)
        self._style()
        self._build()
        self.after(400, self.start)          # folder picker opens as soon as the app opens

    # ------------------------------------------------------------------ look
    def _style(self):
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure("Teal.Horizontal.TProgressbar", troughcolor="#DCE6F5", background=TEAL,
                     bordercolor=CARD, lightcolor=TEAL, darkcolor=TEAL, thickness=8)

    def _build(self):
        self.logo_big = self.logo_small = None
        try:
            img = tk.PhotoImage(file=str(HERE / "assets" / "logo.png"))
            self.logo_small = img.subsample(8, 8)            # 64 px
            self.iconphoto(True, img.subsample(2, 2))
            if sys.platform.startswith("win"):
                self.iconbitmap(str(HERE / "assets" / "logo.ico"))
        except Exception:
            pass

        head = tk.Frame(self, bg=TEAL)
        head.pack(fill="x")
        inner = tk.Frame(head, bg=TEAL)
        inner.pack(padx=24, pady=22, anchor="w")
        if self.logo_small:
            tk.Label(inner, image=self.logo_small, bg=TEAL).pack(side="left", padx=(0, 16))
        txt = tk.Frame(inner, bg=TEAL)
        txt.pack(side="left")
        tk.Label(txt, text="CIL Validator", font=("Segoe UI", 20, "bold"), fg="white", bg=TEAL).pack(anchor="w")
        tk.Label(txt, text="Check CIL mapping, models and images", font=FONT, fg="#CFE3FF", bg=TEAL).pack(anchor="w")

        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True, padx=24, pady=20)

        # folder card
        card = tk.Frame(body, bg=CARD, highlightbackground="#DCE6F5", highlightthickness=1)
        card.pack(fill="x")
        c = tk.Frame(card, bg=CARD)
        c.pack(fill="x", padx=18, pady=16)
        tk.Label(c, text="1   Choose the folder", font=FONT_B, bg=CARD, fg="#101828").pack(anchor="w")
        self.path_lbl = tk.Label(c, text="No folder selected", font=FONT, bg="#F2F6FB", fg=MUTED,
                                 anchor="w", justify="left", wraplength=440, padx=10, pady=8)
        self.path_lbl.pack(fill="x", pady=(0, 12))
        self.btn = make_button(c, "Select Folder and Validate", self.start)
        self.btn.pack(anchor="w")

        # progress card
        self.prog = tk.Frame(body, bg=CARD, highlightbackground="#DCE6F5", highlightthickness=1)
        p = tk.Frame(self.prog, bg=CARD)
        p.pack(fill="x", padx=18, pady=14)
        tk.Label(p, text="2   Validating", font=FONT_B, bg=CARD, fg="#101828").pack(anchor="w")
        self.status = tk.Label(p, text="", font=FONT, bg=CARD, fg=MUTED, anchor="w", wraplength=460, justify="left")
        self.status.pack(fill="x", pady=(2, 8))
        self.bar = ttk.Progressbar(p, mode="indeterminate", style="Teal.Horizontal.TProgressbar")
        self.bar.pack(fill="x")

        # results card
        self.results = tk.Frame(body, bg=CARD, highlightbackground="#DCE6F5", highlightthickness=1)
        r = tk.Frame(self.results, bg=CARD)
        r.pack(fill="x", padx=18, pady=16)
        tk.Label(r, text="3   Result", font=FONT_B, bg=CARD, fg="#101828").pack(anchor="w")
        self.headline = tk.Label(r, text="", font=("Segoe UI", 13, "bold"), bg=CARD, anchor="w")
        self.headline.pack(fill="x", pady=(4, 0))
        self.detail = tk.Label(r, text="", font=FONT, bg=CARD, fg=MUTED, anchor="w", justify="left", wraplength=460)
        self.detail.pack(fill="x", pady=(0, 10))
        chips = tk.Frame(r, bg=CARD)
        chips.pack(fill="x", pady=(0, 14))
        self.nums = {}
        for i, (label, key, fg, bg) in enumerate(CHIPS):
            chip = tk.Frame(chips, bg=bg)
            chip.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0))
            chips.columnconfigure(i, weight=1)
            n = tk.Label(chip, text="0", font=("Segoe UI", 22, "bold"), bg=bg, fg=fg)
            n.pack(pady=(8, 0))
            tk.Label(chip, text=label, font=FONT, bg=bg, fg=fg).pack(pady=(0, 8))
            self.nums[key] = n
        row = tk.Frame(r, bg=CARD)
        row.pack(fill="x")
        make_button(row, "Open report", self.open_report).pack(side="left")
        make_button(row, "Open folder", self.open_folder, primary=False).pack(side="left", padx=8)

    # ------------------------------------------------------------------ flow
    def show(self, which):
        for w in (self.prog, self.results):
            w.pack_forget()
        if which == "prog":
            self.prog.pack(fill="x", pady=(14, 0))
        elif which == "results":
            self.results.pack(fill="x", pady=(14, 0))

    def ask_options(self, folder):
        """Popup shown after the folder is chosen. Returns True/False (list unused files) or None (cancel)."""
        dlg = tk.Toplevel(self)
        dlg.title("Validate folder")
        dlg.configure(bg=CARD)
        dlg.transient(self)
        dlg.resizable(False, False)
        answer = {"v": None}

        def pick(v):
            answer["v"] = v
            dlg.destroy()

        tk.Label(dlg, text="Validate this folder?", font=FONT_B, bg=CARD).pack(padx=18, pady=(16, 4), anchor="w")
        tk.Label(dlg, text=folder, font=FONT, bg=CARD, fg=MUTED, wraplength=420,
                 justify="left").pack(padx=18, anchor="w")
        tk.Label(dlg, text="Do you also want the model files that are not used in the CIL listed?",
                 font=FONT, bg=CARD, wraplength=420, justify="left").pack(padx=18, pady=(10, 8), anchor="w")
        row = tk.Frame(dlg, bg=CARD)
        row.pack(padx=18, pady=(0, 16), anchor="w")
        make_button(row, "Yes, list unused files", lambda: pick(True)).pack(side="left")
        make_button(row, "No, skip them", lambda: pick(False), primary=False).pack(side="left", padx=8)
        make_button(row, "Cancel", lambda: pick(None), primary=False).pack(side="left")
        dlg.protocol("WM_DELETE_WINDOW", lambda: pick(None))
        dlg.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dlg.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dlg.winfo_reqheight()) // 3
        dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        dlg.deiconify()
        dlg.wait_visibility()
        dlg.lift()
        dlg.focus_force()
        dlg.grab_set()
        self.wait_window(dlg)
        return answer["v"]

    def start(self):
        folder = filedialog.askdirectory(
            title="Select the folder with the CIL Excel and its model / image folders",
            mustexist=True, parent=self)
        if not folder:
            return
        choice = self.ask_options(folder)
        if choice is None:                      # Cancel or closed: nothing is validated
            return
        self.unused.set(choice)
        self.folder = folder
        self.path_lbl.config(text=folder, fg="#101828")
        self.launch(folder)

    def launch(self, folder, excel=None):
        self.busy(True)
        self.show("prog")
        threading.Thread(target=self.work, args=(folder, excel), daemon=True).start()
        self.after(100, self.poll)

    def work(self, folder, excel=None):
        try:
            res = core.run_validation(folder, excel=excel, report_unused=self.unused.get(),
                                      progress=lambda m: self.q.put(("msg", m)))
            self.q.put(("done", res))
        except core.NeedsChoice as nc:
            self.q.put(("choose", (folder, nc.candidates)))
        except Exception as e:                 # always shown to the user
            self.q.put(("error", str(e)))

    def poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "msg":
                    self.status.config(text=val)
                elif kind == "done":
                    return self.finish(val)
                elif kind == "choose":
                    return self.choose(*val)
                elif kind == "error":
                    self.busy(False)
                    self.show(None)
                    return messagebox.showerror("CIL Validator", val, parent=self)
        except queue.Empty:
            pass
        self.after(100, self.poll)

    def choose(self, folder, cands):
        self.busy(False)
        dlg = tk.Toplevel(self)
        dlg.title("Which file is the CIL?")
        dlg.configure(bg=CARD)
        dlg.transient(self)
        dlg.grab_set()
        tk.Label(dlg, text="More than one CIL workbook was found. Pick one:", font=FONT_B,
                 bg=CARD).pack(padx=18, pady=(16, 6), anchor="w")
        lb = tk.Listbox(dlg, width=64, height=min(10, len(cands)), exportselection=False, font=FONT,
                        selectbackground=TEAL, relief="flat", highlightthickness=1)
        for c in cands:
            lb.insert("end", str(c.relative_to(folder)))
        lb.selection_set(0)
        lb.pack(padx=18, pady=4)

        def ok():
            sel = cands[lb.curselection()[0]]
            dlg.destroy()
            self.launch(folder, sel)
        make_button(dlg, "Validate this file", ok).pack(pady=14)

    def finish(self, res):
        self.busy(False)
        self.res = res
        c = res.counts
        for _, key, _, _ in CHIPS:
            self.nums[key].config(text=str(c.get(key, 0)))
        errs = c.get("Error", 0)
        if errs:
            self.headline.config(text=f"{errs} error{'s' if errs != 1 else ''} need attention", fg="#B42318")
        else:
            self.headline.config(text="No errors found", fg="#067647")
        self.detail.config(text=f"{res.parts} part numbers and {res.options} option lines checked.\n"
                                f"Saved as {res.report_path.name} (see the 'Validator' tab).")
        self.show("results")

    def _open(self, path, what):
        try:
            open_path(path)
        except Exception as e:               # never fail silently
            messagebox.showerror("CIL Validator", f"Could not open the {what}.\n\n{e}\n\n"
                                 f"You can open it yourself from:\n{path}", parent=self)

    def open_report(self):
        if self.res:
            self._open(self.res.report_path, "report")

    def open_folder(self):
        if self.res:
            self._open(self.res.report_path.parent, "folder")

    def report_callback_exception(self, exc, val, tb):      # any other button error is shown, not hidden
        messagebox.showerror("CIL Validator", f"Something went wrong:\n{val}", parent=self)

    def busy(self, on):
        self.btn.config(state="disabled" if on else "normal")
        if on:
            self.bar.start(12)
            self.status.config(text="Starting...")
        else:
            self.bar.stop()


if __name__ == "__main__":
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)     # sharp text on high DPI screens
        except Exception:
            pass
    App().mainloop()
