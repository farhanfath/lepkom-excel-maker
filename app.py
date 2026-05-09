import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

from main import generate


# ── Stdout redirector ke Text widget ────────────────────────────────────────
class _LogRedirector:
    def __init__(self, widget: tk.Text):
        self._w = widget

    def write(self, text: str):
        self._w.config(state=tk.NORMAL)
        self._w.insert(tk.END, text)
        self._w.see(tk.END)
        self._w.update_idletasks()

    def flush(self):
        pass


# ── Core runner (async) ──────────────────────────────
def _run(master_path: str, log: tk.Text, btn: ttk.Button, out_label: tk.StringVar):
    timestamp = datetime.now().strftime("%d-%m-%Y_%H-%M-%S")
    out_dir = os.path.join("output", timestamp)

    out_label.set(f"Output: {os.path.abspath(out_dir)}")

    old_stdout = sys.stdout
    sys.stdout = _LogRedirector(log)
    try:
        generate(master_path, out_dir)
        print("\nSelesai! Buka folder output untuk melihat hasilnya.")
        messagebox.showinfo(
            "Berhasil",
            f"Spreadsheet berhasil dibuat!\n\nOutput:\n{os.path.abspath(out_dir)}",
        )
    except Exception as exc:
        print(f"\n[ERROR] {exc}")
        messagebox.showerror("Error", str(exc))
    finally:
        sys.stdout = old_stdout
        btn.config(state=tk.NORMAL)


# ── UI ───────────────────────────────────────────────────────────────────────
def main():
    root = tk.Tk()
    root.title("Spreadsheet Maker — Kursus Pengulangan")
    root.geometry("660x500")
    root.resizable(False, False)
    root.configure(bg="#F0F4F8")

    # ── Styles ──────────────────────────────────────────────────────────────
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure("Title.TLabel",  background="#F0F4F8", font=("Segoe UI", 14, "bold"))
    style.configure("Sub.TLabel",    background="#F0F4F8", font=("Segoe UI", 9),  foreground="#555")
    style.configure("Label.TLabel",  background="#F0F4F8", font=("Segoe UI", 10))
    style.configure("Out.TLabel",    background="#F0F4F8", font=("Segoe UI", 9),  foreground="#2563EB")
    style.configure("Gen.TButton",
                    font=("Segoe UI", 11, "bold"),
                    foreground="white",
                    background="#2563EB",
                    padding=10)
    style.map("Gen.TButton",
              background=[("active", "#1D4ED8"), ("disabled", "#93C5FD")],
              foreground=[("disabled", "white")])
    style.configure("Browse.TButton", font=("Segoe UI", 9), padding=4)

    # ── Header ──────────────────────────────────────────────────────────────
    frm_head = tk.Frame(root, bg="#2563EB")
    frm_head.pack(fill=tk.X)
    tk.Label(frm_head, text="  Spreadsheet Maker",
             font=("Segoe UI", 13, "bold"), fg="white", bg="#2563EB",
             pady=12).pack(side=tk.LEFT)
    tk.Label(frm_head, text="Kursus Pengulangan — LEPKOM  ",
             font=("Segoe UI", 9), fg="#BFDBFE", bg="#2563EB",
             pady=12).pack(side=tk.RIGHT)

    # ── Body ────────────────────────────────────────────────────────────────
    body = tk.Frame(root, bg="#F0F4F8", padx=24, pady=18)
    body.pack(fill=tk.BOTH, expand=True)

    # File picker
    ttk.Label(body, text="File Master (.xlsx)", style="Label.TLabel").grid(
        row=0, column=0, sticky=tk.W, pady=(0, 4))

    file_var = tk.StringVar()
    frm_file = tk.Frame(body, bg="#F0F4F8")
    frm_file.grid(row=1, column=0, columnspan=2, sticky=tk.EW, pady=(0, 16))

    file_entry = ttk.Entry(frm_file, textvariable=file_var, width=55,
                           font=("Segoe UI", 9))
    file_entry.pack(side=tk.LEFT, padx=(0, 8))

    def browse():
        path = filedialog.askopenfilename(
            title="Pilih file master spreadsheet",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if path:
            file_var.set(path)

    ttk.Button(frm_file, text="Browse...", style="Browse.TButton",
               command=browse).pack(side=tk.LEFT)

    # Generate button
    def on_generate():
        master = file_var.get().strip()
        if not master:
            messagebox.showwarning("Perhatian", "Pilih file master terlebih dahulu.")
            return
        if not os.path.isfile(master):
            messagebox.showerror("Error", f"File tidak ditemukan:\n{master}")
            return

        btn_gen.config(state=tk.DISABLED)
        log_text.config(state=tk.NORMAL)
        log_text.delete("1.0", tk.END)

        thread = threading.Thread(
            target=_run, args=(master, log_text, btn_gen, out_var), daemon=True
        )
        thread.start()

    btn_gen = ttk.Button(body, text="Generate Spreadsheet",
                         style="Gen.TButton", command=on_generate)
    btn_gen.grid(row=2, column=0, columnspan=2, sticky=tk.EW, pady=(0, 14))

    # Log area
    ttk.Label(body, text="Log", style="Label.TLabel").grid(
        row=3, column=0, sticky=tk.W, pady=(0, 4))

    log_frame = tk.Frame(body, bg="#1E293B", bd=1, relief=tk.FLAT)
    log_frame.grid(row=4, column=0, columnspan=2, sticky=tk.EW)

    log_text = tk.Text(log_frame, height=11, bg="#1E293B", fg="#86EFAC",
                       font=("Consolas", 9), state=tk.DISABLED,
                       relief=tk.FLAT, padx=8, pady=6,
                       insertbackground="white")
    log_text.pack(fill=tk.BOTH, expand=True)

    # Output path label
    out_var = tk.StringVar(value="Output: —")
    ttk.Label(body, textvariable=out_var, style="Out.TLabel").grid(
        row=5, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))

    body.columnconfigure(0, weight=1)

    root.mainloop()


if __name__ == "__main__":
    main()
