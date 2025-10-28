# chatgpchris_pdf_merger_splitter.py
# PDF split & merge desktop app for Windows.
# Run once from PyCharm

import os
import sys
import subprocess
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox

APP_NAME = "chatgpchris PDF Merger & Splitter"
SHORTCUT_FILENAME = "chatgpchris_pdf_merger_splitter.lnk"

# -------------------------
# Auto-install
# -------------------------
def _ensure_package(pkg):
    try:
        __import__(pkg)
    except ImportError:
        try:
            print(f"Installing {pkg}...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])
        except Exception as e:
            print(f"Could not install {pkg}: {e}")

# try to install runtime deps if missing
for _pkg in ("pikepdf", "pywin32"):
    _ensure_package(_pkg)

# import required packages
try:
    import pikepdf
except Exception as e:
    tk.Tk().withdraw()
    messagebox.showerror("Missing dependency", f"pikepdf is required but could not be imported:\n{e}\n\nInstall with: pip install pikepdf")
    sys.exit(1)

try:
    from win32com.client import Dispatch
except Exception as e:
    tk.Tk().withdraw()
    messagebox.showerror("Missing dependency", f"pywin32 (win32com) is required but could not be imported:\n{e}\n\nInstall with: pip install pywin32")
    sys.exit(1)

# -------------------------
# Shortcut creation (only once)
# -------------------------
def _desktop_path():
    return os.path.join(os.path.expanduser("~"), "Desktop")

def _find_pythonw():
    exe = sys.executable  # e.g. ...\venv\Scripts\python.exe
    exe_dir = os.path.dirname(exe)
    candidates = [
        os.path.join(exe_dir, "pythonw.exe"),
        exe.replace("python.exe", "pythonw.exe"),
        os.path.join(os.path.dirname(exe_dir), "pythonw.exe"),
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    # last fallback to sys.executable
    return exe

def create_shortcut_once():
    desktop = _desktop_path()
    shortcut_path = os.path.join(desktop, SHORTCUT_FILENAME)
    # create only if doesn't exist
    if os.path.exists(shortcut_path):
        print("Shortcut already exists:", shortcut_path)
        return

    pythonw = _find_pythonw()
    script = os.path.abspath(sys.argv[0])

    try:
        shell = Dispatch("WScript.Shell")
        sc = shell.CreateShortCut(shortcut_path)
        sc.Targetpath = pythonw
        sc.Arguments = f'"{script}"'
        sc.WorkingDirectory = os.path.dirname(script)
        sc.IconLocation = pythonw
        sc.save()
        print("Created desktop shortcut:", shortcut_path)
    except Exception as e:
        print("Failed to create shortcut:", e)
        # do not crash the app for this; continue silently

# -------------------------
# PDF utilities
# -------------------------
def parse_ranges(ranges_str, total_pages):
    """
    Parse '1-3,5,7-' into list of (start,end) inclusive (1-based).
    Open end like '7-' -> uses total_pages.
    """
    if not ranges_str:
        return []
    parts = [p.strip() for p in ranges_str.split(",") if p.strip()]
    out = []
    for part in parts:
        if "-" in part:
            s, e = part.split("-", 1)
            s = int(s) if s.strip() else 1
            e = int(e) if e.strip() else total_pages
            out.append((s, e))
        else:
            n = int(part)
            out.append((n, n))
    return out

def split_pdf(input_path, ranges_str, output_dir):
    if not os.path.exists(input_path):
        raise FileNotFoundError("Input PDF not found.")
    with pikepdf.Pdf.open(input_path) as pdf:
        total = len(pdf.pages)
        ranges = parse_ranges(ranges_str, total)
        if not ranges:
            raise ValueError("No ranges provided or ranges could not be parsed.")
        base = os.path.splitext(os.path.basename(input_path))[0]
        saved = []
        for i, (s, e) in enumerate(ranges, start=1):
            out_pdf = pikepdf.Pdf.new()
            for pg in range(s - 1, min(e, total)):
                out_pdf.pages.append(pdf.pages[pg])
            out_name = os.path.join(output_dir, f"{base}_part{i}.pdf")
            out_pdf.save(out_name)
            saved.append(out_name)
        return saved

def merge_pdfs(file_list, output_path):
    if not file_list:
        raise ValueError("No files to merge.")
    merged = pikepdf.Pdf.new()
    for f in file_list:
        if not os.path.exists(f):
            raise FileNotFoundError(f"File not found: {f}")
        with pikepdf.Pdf.open(f) as src:
            merged.pages.extend(src.pages)
    merged.save(output_path)
    return output_path

# -------------------------
# GUI app
# -------------------------
class PDFApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry("480x420")
        self.root.resizable(False, False)

        self.mode = tk.StringVar(value="split")
        self.files = []          # ordered list used for merge; single-file for split
        self.output_dir = None

        # Mode
        tk.Label(root, text="Mode:").pack(pady=(8, 2))
        frame_mode = tk.Frame(root)
        frame_mode.pack()
        tk.Radiobutton(frame_mode, text="Split", variable=self.mode, value="split", command=self._on_mode_change).pack(side=tk.LEFT, padx=6)
        tk.Radiobutton(frame_mode, text="Merge", variable=self.mode, value="merge", command=self._on_mode_change).pack(side=tk.LEFT, padx=6)

        # File label + actions
        self.file_label = tk.Label(root, text="No files selected", fg="gray", wraplength=440, justify="left")
        self.file_label.pack(pady=(10, 6))

        btn_frame = tk.Frame(root)
        btn_frame.pack()
        tk.Button(btn_frame, text="Select Files", command=self.select_files, width=18).pack(side=tk.LEFT, padx=6)
        tk.Button(btn_frame, text="Manage Merge Files", command=self.open_merge_window, width=18).pack(side=tk.LEFT, padx=6)

        # Ranges
        tk.Label(root, text="Page Ranges (split):").pack(pady=(12, 2))
        tk.Label(root, text="Example: 1-3,5,7-  → pages 1–3, page 5, pages 7 to end", fg="gray", wraplength=440).pack()
        self.range_entry = tk.Entry(root, width=48)
        self.range_entry.pack(pady=(6, 6))

        # Output folder + Run
        tk.Button(root, text="Select Output Folder", command=self.select_output, width=20).pack(pady=6)
        tk.Button(root, text="Run", command=self.run_action, bg="#007acc", fg="white", width=20).pack(pady=(6,10))

        # Status
        self.status = tk.Label(root, text="", fg="green")
        self.status.pack()

    def _on_mode_change(self):
        # Clear files when changing mode to avoid confusion
        self.files = []
        self._update_file_label()
        self.range_entry.delete(0, tk.END)

    def _update_file_label(self):
        if not self.files:
            self.file_label.config(text="No files selected", fg="gray")
            return
        # show up to three filenames; else show first three + count
        names = [os.path.basename(p) for p in self.files[:3]]
        text = ", ".join(names)
        if len(self.files) > 3:
            text += f", ... ({len(self.files)} files)"
        self.file_label.config(text=text, fg="black")

    def select_files(self):
        if self.mode.get() == "split":
            f = filedialog.askopenfilename(title="Select PDF to split", filetypes=[("PDF files","*.pdf")])
            if f:
                self.files = [f]
                self._update_file_label()
        else:
            # Merge mode: multi-select append in chosen order
            selection = filedialog.askopenfilenames(title="Select PDFs to merge (choose order)", filetypes=[("PDF files","*.pdf")])
            if selection:
                for p in selection:
                    if p not in self.files:
                        self.files.append(p)
                self._update_file_label()

    def open_merge_window(self):
        top = tk.Toplevel(self.root)
        top.title("Manage PDFs for Merge")
        top.geometry("560x380")
        top.transient(self.root)
        top.grab_set()

        frame = tk.Frame(top)
        frame.pack(padx=10, pady=10, fill="both", expand=True)

        scrollbar = tk.Scrollbar(frame)
        self.merge_listbox = tk.Listbox(frame, width=80, height=12, yscrollcommand=scrollbar.set, selectmode=tk.SINGLE)
        scrollbar.config(command=self.merge_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.merge_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # populate initial list
        for p in self.files:
            self.merge_listbox.insert(tk.END, p)

        # double-click to remove that entry
        def on_double(evt):
            sel = self.merge_listbox.curselection()
            if not sel:
                return
            idx = sel[0]
            val = self.merge_listbox.get(idx)
            self.merge_listbox.delete(idx)
            try:
                self.files.remove(val)
            except ValueError:
                pass
            self._update_file_label()

        self.merge_listbox.bind("<Double-Button-1>", on_double)

        # buttons
        btns = tk.Frame(top)
        btns.pack(pady=8)
        def add_file():
            f = filedialog.askopenfilename(title="Choose PDF to add", filetypes=[("PDF files","*.pdf")])
            if f and f not in self.files:
                self.files.append(f)
                self.merge_listbox.insert(tk.END, f)
                self._update_file_label()

        def remove_selected():
            sel = list(self.merge_listbox.curselection())
            if not sel:
                return
            for i in reversed(sel):
                val = self.merge_listbox.get(i)
                try:
                    self.files.remove(val)
                except ValueError:
                    pass
                self.merge_listbox.delete(i)
            self._update_file_label()

        def done():
            top.destroy()

        tk.Button(btns, text="Add File", command=add_file, width=14).pack(side=tk.LEFT, padx=6)
        tk.Button(btns, text="Remove Selected", command=remove_selected, width=16).pack(side=tk.LEFT, padx=6)
        tk.Button(btns, text="Done", command=done, width=12, bg="#007acc", fg="white").pack(side=tk.LEFT, padx=6)

        top.wait_window()

    def select_output(self):
        d = filedialog.askdirectory(title="Select output folder")
        if d:
            self.output_dir = d
            self.status.config(text=f"Output folder: {d}", fg="black")

    def run_action(self):
        try:
            if self.mode.get() == "split":
                if not self.files:
                    messagebox.showwarning("No file", "Select a PDF to split first.")
                    return
                if not self.output_dir:
                    messagebox.showwarning("No output", "Select an output folder first.")
                    return
                total = len(pikepdf.Pdf.open(self.files[0]).pages)
                ranges = parse_ranges(self.range_entry.get().strip(), total)
                if not ranges:
                    messagebox.showwarning("Invalid ranges", "Provide page ranges like 1-3,5,7-")
                    return
                saved = split_pdf(self.files[0], self.range_entry.get().strip(), self.output_dir)
                self.status.config(text=f"Split complete ✔ ({len(saved)} files)")
                messagebox.showinfo("Done", f"Split complete: {len(saved)} files saved to\n{self.output_dir}")

            else:  # merge
                if len(self.files) < 2:
                    messagebox.showwarning("Need more", "Add at least two PDFs to merge.")
                    return
                if not self.output_dir:
                    messagebox.showwarning("No output", "Select an output folder first.")
                    return
                out = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF files","*.pdf")], title="Save merged PDF as")
                if not out:
                    return
                merge_pdfs(self.files, out)
                self.status.config(text="Merge complete ✔")
                messagebox.showinfo("Done", f"Merged file saved to:\n{out}")

        except Exception as ex:
            tb = traceback.format_exc()
            print(tb)
            messagebox.showerror("Error", f"{ex}\n\nSee console for details.")

# -------------------------
# Entrypoint
# -------------------------
def main():
    create_shortcut_once()
    root = tk.Tk()
    app = PDFApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
