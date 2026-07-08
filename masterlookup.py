import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
import os


class HostnameMatcherApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Firewall Hostname Matcher - VLOOKUP Tool")
        self.root.geometry("880x650")

        # Data holders
        self.master_wb = None
        self.master_path = None
        self.sheet_rows = {}          # sheet_name -> {"include": BooleanVar, "col_var": StringVar, "headers": [...]}
        self.hostlist_wb = None
        self.hostlist_path = None
        self.hostlist_sheet_name = None
        self.hostlist_col_var = tk.StringVar()
        self.hostlist_headers = []
        self.match_results = []       # list of dicts, filled after Run Match

        self._build_ui()

    # ---------------------------------------------------------- UI BUILD
    def _build_ui(self):
        pad = {"padx": 8, "pady": 6}

        # ---- Section 1: Master Workbook ----
        frame1 = ttk.LabelFrame(self.root, text="1) Master Workbook (Firewall Rule Review - multi-sheet)")
        frame1.pack(fill="x", **pad)

        ttk.Button(frame1, text="Browse Master Workbook",
                   command=self.load_master_workbook).pack(side="left", padx=6, pady=6)
        self.master_path_label = ttk.Label(frame1, text="No file selected", foreground="gray")
        self.master_path_label.pack(side="left", padx=6)

        # ---- Section 2: Sheet + column selection (scrollable) ----
        frame2 = ttk.LabelFrame(self.root, text="2) Select sheets to include + hostname column per sheet")
        frame2.pack(fill="both", expand=True, **pad)

        canvas = tk.Canvas(frame2, height=280)
        scrollbar = ttk.Scrollbar(frame2, orient="vertical", command=canvas.yview)
        self.sheet_frame = ttk.Frame(canvas)

        self.sheet_frame.bind(
            "<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.sheet_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # header row
        hdr = ttk.Frame(self.sheet_frame)
        hdr.pack(fill="x", pady=(0, 4))
        ttk.Label(hdr, text="Include", width=8, font=("", 9, "bold")).pack(side="left")
        ttk.Label(hdr, text="Sheet Name", width=25, font=("", 9, "bold")).pack(side="left")
        ttk.Label(hdr, text="Hostname Column", width=30, font=("", 9, "bold")).pack(side="left")

        # ---- Section 3: Hostname list file ----
        frame3 = ttk.LabelFrame(self.root, text="3) Hostname List File (jise check karna hai)")
        frame3.pack(fill="x", **pad)

        ttk.Button(frame3, text="Browse Hostname List",
                   command=self.load_hostlist_file).pack(side="left", padx=6, pady=6)
        self.hostlist_path_label = ttk.Label(frame3, text="No file selected", foreground="gray")
        self.hostlist_path_label.pack(side="left", padx=6)

        row3b = ttk.Frame(frame3)
        row3b.pack(fill="x", padx=6, pady=4)
        ttk.Label(row3b, text="Sheet:").pack(side="left")
        self.hostlist_sheet_combo = ttk.Combobox(row3b, state="readonly", width=20)
        self.hostlist_sheet_combo.pack(side="left", padx=6)
        self.hostlist_sheet_combo.bind("<<ComboboxSelected>>", self.on_hostlist_sheet_change)

        ttk.Label(row3b, text="Hostname Column:").pack(side="left", padx=(20, 0))
        self.hostlist_col_combo = ttk.Combobox(row3b, textvariable=self.hostlist_col_var,
                                                state="readonly", width=25)
        self.hostlist_col_combo.pack(side="left", padx=6)

        # ---- Section 4: Run + status ----
        frame4 = ttk.Frame(self.root)
        frame4.pack(fill="x", **pad)

        ttk.Button(frame4, text="Run Match", command=self.run_match).pack(side="left", padx=6)
        ttk.Button(frame4, text="Save Output Excel", command=self.save_output).pack(side="left", padx=6)

        self.status_label = ttk.Label(self.root, text="Ready.", foreground="blue")
        self.status_label.pack(fill="x", padx=10, pady=4)

        # ---- Section 5: Results preview ----
        frame5 = ttk.LabelFrame(self.root, text="Results Preview")
        frame5.pack(fill="both", expand=True, **pad)

        cols = ("Hostname", "Status", "Matched_Sheet", "Matched_Column", "Matched_Row")
        self.tree = ttk.Treeview(frame5, columns=cols, show="headings", height=10)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=150)
        self.tree.pack(fill="both", expand=True, side="left")
        tree_scroll = ttk.Scrollbar(frame5, orient="vertical", command=self.tree.yview)
        tree_scroll.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=tree_scroll.set)

    # ---------------------------------------------------------- MASTER WORKBOOK
    def load_master_workbook(self):
        path = filedialog.askopenfilename(
            title="Select Master Workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm")]
        )
        if not path:
            return
        try:
            self.master_wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        except Exception as e:
            messagebox.showerror("Error", f"Workbook load nahi hui:\n{e}")
            return

        self.master_path = path
        self.master_path_label.config(text=os.path.basename(path), foreground="black")

        # Clear old rows
        for widget in self.sheet_frame.winfo_children()[1:]:
            widget.destroy()
        self.sheet_rows = {}

        for sheet_name in self.master_wb.sheetnames:
            ws = self.master_wb[sheet_name]
            headers = self._get_headers(ws)

            row = ttk.Frame(self.sheet_frame)
            row.pack(fill="x", pady=2)

            include_var = tk.BooleanVar(value=True)
            ttk.Checkbutton(row, variable=include_var, width=6).pack(side="left")
            ttk.Label(row, text=sheet_name, width=25).pack(side="left")

            col_var = tk.StringVar()
            combo = ttk.Combobox(row, textvariable=col_var, state="readonly", width=30,
                                  values=headers)
            if headers:
                combo.current(0)
            combo.pack(side="left")

            self.sheet_rows[sheet_name] = {
                "include": include_var,
                "col_var": col_var,
                "headers": headers,
            }

        self.status_label.config(
            text=f"Master workbook loaded: {len(self.master_wb.sheetnames)} sheets found.",
            foreground="blue"
        )

    def _get_headers(self, ws, header_row=1, max_col_scan=60):
        """Returns list like ['A: Hostname', 'B: IP Address', ...] for dropdown display."""
        headers = []
        try:
            row_cells = next(ws.iter_rows(min_row=header_row, max_row=header_row,
                                           max_col=max_col_scan, values_only=True))
        except StopIteration:
            return headers
        for idx, val in enumerate(row_cells, start=1):
            col_letter = openpyxl.utils.get_column_letter(idx)
            label = f"{col_letter}: {val if val is not None else '(blank)'}"
            headers.append(label)
        return headers

    # ---------------------------------------------------------- HOSTLIST FILE
    def load_hostlist_file(self):
        path = filedialog.askopenfilename(
            title="Select Hostname List File",
            filetypes=[("Excel files", "*.xlsx *.xlsm")]
        )
        if not path:
            return
        try:
            self.hostlist_wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        except Exception as e:
            messagebox.showerror("Error", f"Hostname list file load nahi hui:\n{e}")
            return

        self.hostlist_path = path
        self.hostlist_path_label.config(text=os.path.basename(path), foreground="black")

        self.hostlist_sheet_combo["values"] = self.hostlist_wb.sheetnames
        self.hostlist_sheet_combo.current(0)
        self.on_hostlist_sheet_change()

    def on_hostlist_sheet_change(self, event=None):
        sheet_name = self.hostlist_sheet_combo.get()
        if not sheet_name:
            return
        self.hostlist_sheet_name = sheet_name
        ws = self.hostlist_wb[sheet_name]
        headers = self._get_headers(ws)
        self.hostlist_col_combo["values"] = headers
        if headers:
            self.hostlist_col_combo.current(0)

    # ---------------------------------------------------------- MATCH LOGIC
    @staticmethod
    def _col_index_from_label(label):
        """'C: Hostname' -> column index (int)"""
        col_letter = label.split(":")[0].strip()
        return openpyxl.utils.column_index_from_string(col_letter)

    @staticmethod
    def _normalize(value):
        if value is None:
            return ""
        return str(value).strip().lower()

    def run_match(self):
        if not self.master_wb:
            messagebox.showwarning("Missing", "Pehle Master Workbook load karo.")
            return
        if not self.hostlist_wb or not self.hostlist_col_var.get():
            messagebox.showwarning("Missing", "Pehle Hostname List file aur column select karo.")
            return

        # Build lookup index: normalized_hostname -> (sheet, col_label, row_number)
        lookup_index = {}
        selected_sheets = {name: cfg for name, cfg in self.sheet_rows.items()
                            if cfg["include"].get() and cfg["col_var"].get()}

        if not selected_sheets:
            messagebox.showwarning("Missing", "Kam se kam ek sheet select karo (Include tick + column).")
            return

        self.status_label.config(text="Matching chal raha hai...", foreground="orange")
        self.root.update_idletasks()

        for sheet_name, cfg in selected_sheets.items():
            ws = self.master_wb[sheet_name]
            col_idx = self._col_index_from_label(cfg["col_var"].get())
            for row_num, row in enumerate(
                ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx, values_only=True),
                start=2
            ):
                cell_val = row[0]
                norm = self._normalize(cell_val)
                if norm and norm not in lookup_index:
                    lookup_index[norm] = (sheet_name, cfg["col_var"].get(), row_num)

        # Read hostname list
        hl_ws = self.hostlist_wb[self.hostlist_sheet_name]
        hl_col_idx = self._col_index_from_label(self.hostlist_col_var.get())

        results = []
        for row in hl_ws.iter_rows(min_row=2, min_col=hl_col_idx, max_col=hl_col_idx, values_only=True):
            raw_val = row[0]
            if raw_val is None or str(raw_val).strip() == "":
                continue
            norm = self._normalize(raw_val)
            if norm in lookup_index:
                sheet_name, col_label, row_num = lookup_index[norm]
                results.append({
                    "Hostname": raw_val,
                    "Status": "Reviewed",
                    "Matched_Sheet": sheet_name,
                    "Matched_Column": col_label,
                    "Matched_Row": row_num,
                })
            else:
                results.append({
                    "Hostname": raw_val,
                    "Status": "Not Reviewed",
                    "Matched_Sheet": "",
                    "Matched_Column": "",
                    "Matched_Row": "",
                })

        self.match_results = results

        # Update preview table
        for item in self.tree.get_children():
            self.tree.delete(item)
        for r in results:
            self.tree.insert("", "end", values=(
                r["Hostname"], r["Status"], r["Matched_Sheet"], r["Matched_Column"], r["Matched_Row"]
            ))

        reviewed = sum(1 for r in results if r["Status"] == "Reviewed")
        not_reviewed = len(results) - reviewed
        self.status_label.config(
            text=f"Match complete. Total: {len(results)} | Reviewed: {reviewed} | Not Reviewed: {not_reviewed}",
            foreground="green"
        )

    # ---------------------------------------------------------- SAVE OUTPUT
    def save_output(self):
        if not self.match_results:
            messagebox.showwarning("Missing", "Pehle 'Run Match' chalao.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save Output Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="hostname_match_result.xlsx"
        )
        if not save_path:
            return

        out_wb = openpyxl.Workbook()
        ws = out_wb.active
        ws.title = "Match Result"

        headers = ["Hostname", "Status", "Matched_Sheet", "Matched_Column", "Matched_Row"]
        ws.append(headers)
        for cell in ws[1]:
            cell.font = openpyxl.styles.Font(bold=True)

        for r in self.match_results:
            ws.append([r["Hostname"], r["Status"], r["Matched_Sheet"], r["Matched_Column"], r["Matched_Row"]])

        # Simple conditional coloring: red for Not Reviewed, green for Reviewed
        red_fill = openpyxl.styles.PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        green_fill = openpyxl.styles.PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        for row_num in range(2, ws.max_row + 1):
            status_cell = ws.cell(row=row_num, column=2)
            if status_cell.value == "Not Reviewed":
                status_cell.fill = red_fill
            elif status_cell.value == "Reviewed":
                status_cell.fill = green_fill

        # Auto column width
        for col_cells in ws.columns:
            length = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = min(max(length + 2, 12), 40)

        try:
            out_wb.save(save_path)
        except Exception as e:
            messagebox.showerror("Error", f"Save nahi hua:\n{e}")
            return

        messagebox.showinfo("Done", f"Output saved:\n{save_path}")
        self.status_label.config(text=f"Saved: {save_path}", foreground="green")


if __name__ == "__main__":
    root = tk.Tk()
    app = HostnameMatcherApp(root)
    root.mainloop()