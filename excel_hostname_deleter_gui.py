"""
Tkinter GUI - Excel upload karke hostname suffix ke basis pe rows delete karna.

Requirements:
    pip install openpyxl --break-system-packages

Run:
    python3 excel_hostname_deleter_gui.py
"""

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import openpyxl
import os


class ExcelDeleterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Hostname Row Deleter")
        self.root.geometry("560x480")
        self.root.resizable(False, False)

        self.file_path = tk.StringVar()

        # ---------- File Upload ----------
        frame_file = tk.LabelFrame(root, text="1. Excel File", padx=10, pady=10)
        frame_file.pack(fill="x", padx=15, pady=10)

        tk.Entry(frame_file, textvariable=self.file_path, width=50, state="readonly").pack(
            side="left", padx=(0, 10), fill="x", expand=True
        )
        tk.Button(frame_file, text="Browse...", command=self.browse_file).pack(side="left")

        # ---------- Inputs ----------
        frame_inputs = tk.LabelFrame(root, text="2. Details", padx=10, pady=10)
        frame_inputs.pack(fill="x", padx=15, pady=10)

        tk.Label(frame_inputs, text="Column Name:").grid(row=0, column=0, sticky="w", pady=5)
        self.column_entry = tk.Entry(frame_inputs, width=30)
        self.column_entry.insert(0, "Hostname")
        self.column_entry.grid(row=0, column=1, sticky="w", pady=5)

        tk.Label(frame_inputs, text="Suffix (last digits):").grid(row=1, column=0, sticky="w", pady=5)
        self.suffix_entry = tk.Entry(frame_inputs, width=30)
        self.suffix_entry.grid(row=1, column=1, sticky="w", pady=5)

        # ---------- Process Button ----------
        tk.Button(
            root,
            text="Process & Delete Rows",
            bg="#d9534f",
            fg="white",
            font=("Arial", 10, "bold"),
            command=self.process_file,
        ).pack(pady=10)

        # ---------- Log Box ----------
        frame_log = tk.LabelFrame(root, text="Log", padx=10, pady=10)
        frame_log.pack(fill="both", expand=True, padx=15, pady=10)

        self.log_box = scrolledtext.ScrolledText(frame_log, height=12, state="disabled")
        self.log_box.pack(fill="both", expand=True)

    def log(self, msg):
        self.log_box.config(state="normal")
        self.log_box.insert(tk.END, msg + "\n")
        self.log_box.see(tk.END)
        self.log_box.config(state="disabled")

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="Excel file select karo",
            filetypes=[("Excel files", "*.xlsx *.xlsm")],
        )
        if path:
            self.file_path.set(path)

    def process_file(self):
        path = self.file_path.get().strip()
        suffix = self.suffix_entry.get().strip()
        column_name = self.column_entry.get().strip() or "Hostname"

        if not path:
            messagebox.showerror("Error", "Pehle Excel file select karo.")
            return
        if not suffix:
            messagebox.showerror("Error", "Suffix (last digits) daalo.")
            return

        try:
            wb = openpyxl.load_workbook(path)
            ws = wb.active

            header = [cell.value for cell in ws[1]]
            if column_name not in header:
                messagebox.showerror(
                    "Error", f"Column '{column_name}' nahi mila.\nAvailable: {header}"
                )
                return
            col_idx = header.index(column_name) + 1

            rows_to_delete = []
            for row in range(2, ws.max_row + 1):
                val = ws.cell(row=row, column=col_idx).value
                if val is not None and str(val).strip().endswith(suffix):
                    rows_to_delete.append(row)

            if not rows_to_delete:
                self.log(f"⚠️  Koi row nahi mili jiska hostname '{suffix}' se end ho raha ho.")
                messagebox.showinfo("Result", "Koi matching row nahi mili.")
                return

            self.log_box.config(state="normal")
            self.log_box.delete(1.0, tk.END)
            self.log_box.config(state="disabled")

            for row in reversed(rows_to_delete):
                hostname_val = ws.cell(row=row, column=col_idx).value
                ws.delete_rows(row)
                self.log(f"🗑️  Deleted -> {hostname_val}")

            base, ext = os.path.splitext(path)
            out_path = f"{base}_updated{ext}"
            wb.save(out_path)

            self.log(f"\n✅ Total {len(rows_to_delete)} rows delete hue.")
            self.log(f"📁 Saved: {out_path}")
            messagebox.showinfo("Done", f"{len(rows_to_delete)} rows delete hue.\nSaved: {out_path}")

        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.log(f"❌ Error: {e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelDeleterApp(root)
    root.mainloop()
