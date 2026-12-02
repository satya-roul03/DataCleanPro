import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import pandas as pd
from app_core import *

class DataCleanerDesktop:
    def __init__(self, root):
        self.root = root
        self.root.title("DataCleaner Pro - Desktop")
        self.root.geometry("1250x780")
        self.root.minsize(950, 600)
        self.root.configure(bg="#f4f7fb")
        self.df = None
        self.original = None
        self.file = None
        self.history = []
        self.actions = []
        self._style()
        self._build()

    def _style(self):
        style = ttk.Style()
        try: style.theme_use("clam")
        except tk.TclError: pass
        style.configure("TFrame", background="#f4f7fb")
        style.configure("TLabel", background="#f4f7fb", foreground="#172033", font=("Segoe UI", 10))
        style.configure("Title.TLabel", font=("Segoe UI", 22, "bold"), foreground="#172033")
        style.configure("TButton", font=("Segoe UI", 10), padding=7)
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def _build(self):
        top = ttk.Frame(self.root, padding=16); top.pack(fill="x")
        ttk.Label(top, text="DataCleaner Pro", style="Title.TLabel").pack(side="left")
        ttk.Button(top, text="Open dataset", command=self.open_file).pack(side="right", padx=4)
        ttk.Button(top, text="Save cleaned file", command=self.save).pack(side="right", padx=4)
        self.status = ttk.Label(self.root, text="Open a CSV or Excel file to begin.")
        self.status.pack(fill="x", padx=18)
        body = ttk.Frame(self.root, padding=12); body.pack(fill="both", expand=True)
        side = ttk.Frame(body, padding=10); side.pack(side="left", fill="y")
        ttk.Label(side, text="CLEANING TOOLS", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0,8))
        buttons = [
            ("Remove duplicates", self.duplicates), ("Handle missing values", self.missing),
            ("Standardize column names", self.standardize), ("Clean text", self.text_clean),
            ("Convert data type", self.convert), ("Drop columns", self.drop_cols),
            ("Handle outliers", self.outliers), ("Undo last action", self.undo),
            ("Automatic suggestions", self.suggestions), ("Validate data", self.validate),
            ("Cleaning report", self.report),
        ]
        for label, command in buttons:
            ttk.Button(side, text=label, command=command, width=24).pack(fill="x", pady=3)
        self.metrics = ttk.Label(side, text="Rows: —\nColumns: —\nMissing: —\nDuplicates: —", justify="left")
        self.metrics.pack(anchor="w", pady=18)
        area = ttk.Frame(body); area.pack(side="left", fill="both", expand=True, padx=(12,0))
        ttk.Label(area, text="DATA PREVIEW", font=("Segoe UI", 11, "bold")).pack(anchor="w")
        self.table_frame = ttk.Frame(area); self.table_frame.pack(fill="both", expand=True, pady=8)
        self.tree = ttk.Treeview(self.table_frame, show="headings")
        y = ttk.Scrollbar(self.table_frame, orient="vertical", command=self.tree.yview)
        x = ttk.Scrollbar(self.table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
        self.tree.grid(row=0,column=0,sticky="nsew"); y.grid(row=0,column=1,sticky="ns"); x.grid(row=1,column=0,sticky="ew")
        self.table_frame.rowconfigure(0,weight=1); self.table_frame.columnconfigure(0,weight=1)
        self.log = tk.Text(area, height=7, wrap="word", bg="white", fg="#172033", relief="flat")
        self.log.pack(fill="x", pady=(4,0))
        self.log.insert("end", "Activity log will appear here.\n"); self.log.configure(state="disabled")

    def note(self, message):
        self.log.configure(state="normal"); self.log.insert("end", message + "\n")
        self.log.see("end"); self.log.configure(state="disabled")

    def require_data(self):
        if self.df is None:
            messagebox.showwarning("No dataset", "Open a dataset first."); return False
        return True

    def record(self, description):
        self.history.append(self.df.copy(deep=True))
        self.actions.append(description)
        self.refresh(); self.note(description)

    def open_file(self):
        path = filedialog.askopenfilename(filetypes=[("Data files","*.csv *.xlsx *.xls"),("All files","*.*")])
        if not path: return
        try:
            sheets = excel_sheets(path)
            sheet = 0
            if sheets:
                from tkinter.simpledialog import askstring
                choice = askstring("Excel sheet", "Available sheets:\n" + "\n".join(sheets) + "\n\nEnter sheet name (blank = first):")
                if choice and choice in sheets: sheet = choice
            self.df = load_dataset(path, sheet)
            self.original = self.df.copy(deep=True); self.file = Path(path)
            self.history.clear(); self.actions.clear()
            self.status.config(text=f"Loaded: {self.file}"); self.refresh(); self.note(f"Loaded {self.df.shape}")
        except Exception as e: messagebox.showerror("Import error", str(e))

    def refresh(self):
        if self.df is None: return
        p = profile_data(self.df)
        self.metrics.config(text=f"Rows: {p['rows']:,}\nColumns: {p['columns']:,}\nMissing: {p['missing']:,}\nDuplicates: {p['duplicates']:,}\nMemory: {p['memory_mb']} MB")
        cols = [str(c) for c in self.df.columns]
        self.tree.delete(*self.tree.get_children()); self.tree["columns"] = cols
        for c in cols:
            self.tree.heading(c, text=c); self.tree.column(c, width=130, minwidth=80, stretch=False)
        # Limit UI preview for responsiveness; full dataset remains in memory.
        for row in self.df.head(500).itertuples(index=False, name=None):
            self.tree.insert("", "end", values=[("" if pd.isna(v) else str(v)[:200]) for v in row])
        self.status.config(text=f"{self.file.name if self.file else 'Dataset'} | Showing first {min(500,len(self.df)):,} rows of {len(self.df):,}")

    def choose_columns(self, title="Select columns", allow_all=True):
        if not self.require_data(): return None
        cols = list(map(str, self.df.columns))
        prompt = "Enter comma-separated column names" + (" or ALL" if allow_all else "") + ":\n\n" + ", ".join(cols)
        from tkinter.simpledialog import askstring
        value = askstring(title, prompt)
        if value is None: return None
        if allow_all and value.strip().upper() == "ALL": return cols
        selected = [x.strip() for x in value.split(",") if x.strip()]
        invalid = [x for x in selected if x not in cols]
        if invalid: messagebox.showerror("Invalid columns", str(invalid)); return None
        return selected

    def duplicates(self):
        if not self.require_data(): return
        count = int(self.df.duplicated().sum())
        if not count: messagebox.showinfo("Duplicates", "No exact duplicate rows found."); return
        from tkinter.simpledialog import askstring
        method = askstring("Remove duplicates", f"{count} duplicate rows found. Keep first, last, or remove all copies? (first/last/all)", initialvalue="first")
        if method not in ("first","last","all"): return
        self.record(f"Removed duplicate rows ({method})")
        self.df = self.df.drop_duplicates(keep=False if method=="all" else method)
        self.refresh()

    def missing(self):
        if not self.require_data(): return
        cols = self.choose_columns("Missing values")
        if not cols: return
        from tkinter.simpledialog import askstring
        method = askstring("Fill strategy", "Choose: Drop rows / Mean / Median / Mode / Custom value / Median for numeric / mode for text")
        if not method: return
        custom = None
        if method == "Custom value":
            custom = askstring("Custom value", "Value to use for missing cells:")
        if method == "Drop column":
            if not messagebox.askyesno("Confirm", "Drop selected columns?"): return
        try:
            new = clean_missing(self.df, cols, method, custom)
            self.record(f"Missing-value treatment: {method} on {cols}")
            self.df = new; self.refresh()
        except Exception as e: messagebox.showerror("Cleaning error", str(e))

    def standardize(self):
        if not self.require_data(): return
        self.record("Standardized column names")
        self.df = standardize_column_names(self.df); self.refresh()

    def text_clean(self):
        if not self.require_data(): return
        cols = self.choose_columns("Text cleaning")
        if not cols: return
        from tkinter.simpledialog import askstring
        op = askstring("Text operation", "Choose: Trim whitespace / Collapse repeated spaces / Lowercase / Uppercase / Title case")
        if not op: return
        self.record(f"Text operation: {op} on {cols}")
        self.df = clean_text(self.df, cols, op); self.refresh()

    def convert(self):
        if not self.require_data(): return
        cols = self.choose_columns("Convert data type", allow_all=False)
        if not cols: return
        from tkinter.simpledialog import askstring
        target = askstring("Target type", "Choose: Integer / Float / Text / Datetime / Boolean")
        if not target: return
        self.record(f"Converted {cols[0]} to {target}")
        self.df = convert_column(self.df, cols[0], target); self.refresh()

    def drop_cols(self):
        if not self.require_data(): return
        cols = self.choose_columns("Drop columns")
        if not cols: return
        if not messagebox.askyesno("Confirm", f"Drop these columns?\n{cols}"): return
        self.record(f"Dropped columns: {cols}")
        self.df = self.df.drop(columns=cols); self.refresh()

    def outliers(self):
        if not self.require_data(): return
        cols = list(self.df.select_dtypes(include="number").columns)
        if not cols: messagebox.showinfo("Outliers", "No numeric columns."); return
        from tkinter.simpledialog import askstring
        col = askstring("Outlier column", "Numeric columns:\n"+", ".join(cols)+"\n\nEnter one column:")
        if col not in cols: return
        method = askstring("Outlier treatment", "Choose: Cap using IQR / Remove outlier rows", initialvalue="Cap using IQR")
        if method not in ("Cap using IQR","Remove outlier rows"): return
        new, count, low, high = apply_outliers(self.df, col, method)
        self.record(f"Outliers on {col}: {method} ({count} flagged; IQR bounds {low}, {high})")
        self.df = new; self.refresh()

    def undo(self):
        if not self.require_data(): return
        if not self.history: messagebox.showinfo("Undo", "Nothing to undo."); return
        self.df = self.history.pop()
        if self.actions: self.actions.pop()
        self.refresh(); self.note("Undid last operation.")

    def suggestions(self):
        if not self.require_data(): return
        messagebox.showinfo("Automatic suggestions", "\n\n".join(automatic_suggestions(self.df)))

    def validate(self):
        if not self.require_data(): return
        cols = self.choose_columns("Validation columns")
        if not cols: return
        from tkinter.simpledialog import askstring
        kind = askstring("Validation type", "Choose: email / phone / date")
        if kind not in ("email","phone","date"): return
        result = validate_columns(self.df, [c for c in cols if kind=="email"],
                                  [c for c in cols if kind=="phone"],
                                  [c for c in cols if kind=="date"])
        messagebox.showinfo("Validation results", result.to_string(index=False) if not result.empty else "No validation results.")

    def report(self):
        if not self.require_data(): return
        target = self.file.with_name(self.file.stem + "_cleaned.xlsx") if self.file else Path.cwd()/"cleaned.xlsx"
        path = filedialog.asksaveasfilename(initialdir=str(target.parent), initialfile=target.name,
                    defaultextension=".xlsx", filetypes=[("Excel","*.xlsx"),("CSV","*.csv")])
        if not path: return
        try:
            save_dataset(self.df, path)
            rp = make_report(self.original, self.df, self.actions, Path(path))
            messagebox.showinfo("Saved", f"Dataset saved:\n{path}\n\nReport:\n{rp}")
        except Exception as e: messagebox.showerror("Save error", str(e))

    def save(self):
        self.report()

if __name__ == "__main__":
    root = tk.Tk()
    app = DataCleanerDesktop(root)
    root.mainloop()
