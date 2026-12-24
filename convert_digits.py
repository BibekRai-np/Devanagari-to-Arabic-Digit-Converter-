import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os
import traceback

DEVANAGARI_DIGITS = '०१२३४५६७८९'
ARABIC_DIGITS = '0123456789'
TRANS_TABLE = str.maketrans(DEVANAGARI_DIGITS, ARABIC_DIGITS)


def convert_value(value):
    if pd.isna(value):
        return value
    if isinstance(value, str):
        return value.translate(TRANS_TABLE)
    return value


class DevanagariToArabicApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Devanagari to Arabic Digit Converter")
        self.root.geometry("640x460")
        self.root.resizable(False, False)

        self.file_path = None
        self.df = None
        self._build_ui()

    def _build_ui(self):
        tk.Label(self.root, text="Devanagari → Arabic Digit Converter",
                 font=("Segoe UI", 15, "bold"), fg="#1a237e").pack(pady=(15, 6))
        tk.Label(self.root, text="Upload an Excel file and convert ०१२३४५६७८९ → 0123456789",
                 font=("Segoe UI", 10), fg="#555").pack(pady=(0, 10))

        f1 = tk.LabelFrame(self.root, text="Step 1: Select Excel File", padx=10, pady=8)
        f1.pack(fill="x", padx=20, pady=5)
        self.file_label = tk.Label(f1, text="No file selected", anchor="w",
                                   fg="gray", font=("Segoe UI", 9))
        self.file_label.pack(side="left", fill="x", expand=True)
        tk.Button(f1, text="Browse...", command=self.browse_file,
                  bg="#1565c0", fg="white", font=("Segoe UI", 9, "bold"),
                  padx=12, relief="flat").pack(side="right")

        f2 = tk.LabelFrame(self.root, text="Step 2: Select Column to Convert", padx=10, pady=8)
        f2.pack(fill="x", padx=20, pady=5)
        self.column_var = tk.StringVar()
        self.column_combo = ttk.Combobox(f2, textvariable=self.column_var,
                                         state="disabled", font=("Segoe UI", 9))
        self.column_combo.pack(fill="x")
        self.column_combo.bind("<<ComboboxSelected>>", lambda e: self._update_preview())

        f3 = tk.LabelFrame(self.root, text="Preview (First 5 Rows)", padx=10, pady=8)
        f3.pack(fill="both", expand=True, padx=20, pady=5)
        self.preview_text = tk.Text(f3, height=7, font=("Consolas", 9),
                                    bg="#f5f5f5", relief="flat", state="disabled")
        self.preview_text.pack(fill="both", expand=True)

        self.status_label = tk.Label(self.root, text="Waiting for file...",
                                     fg="#777", font=("Segoe UI", 9))
        self.status_label.pack(pady=(5, 2))

        self.btn_convert = tk.Button(self.root, text="Convert & Save Excel",
                                     command=self.convert_and_save,
                                     bg="#2e7d32", fg="white",
                                     font=("Segoe UI", 11, "bold"),
                                     padx=20, pady=8, relief="flat", state="disabled")
        self.btn_convert.pack(pady=(5, 12))

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        self.file_path = path
        self.file_label.config(text=os.path.basename(path), fg="#1b5e20")

        try:
            # engine='openpyxl' for .xlsx / .xlsm; 'xlrd' for old .xls
            ext = os.path.splitext(path)[1].lower()
            if ext == ".xls":
                self.df = pd.read_excel(path, dtype=str, engine="xlrd")
            else:
                self.df = pd.read_excel(path, dtype=str, engine="openpyxl")
        except Exception as e:
            messagebox.showerror(
                "Error",
                f"Could not read Excel file:\n{e}\n\n"
                f"Tip: If this is an old .xls file, run:\n"
                f"    py -m pip install xlrd\n"
                f"Or save it as .xlsx first.",
            )
            return

        cols = list(self.df.columns)
        self.column_combo["values"] = cols
        self.column_combo["state"] = "readonly"

        auto_col = None
        for col in cols:
            if self.df[col].astype(str).str.contains(
                f"[{DEVANAGARI_DIGITS}]", regex=True, na=False).any():
                auto_col = col
                break
        if auto_col is None and cols:
            auto_col = cols[0]
        if auto_col:
            self.column_var.set(auto_col)

        self.btn_convert.config(state="normal")
        self.status_label.config(
            text=f"Loaded {len(self.df)} rows, {len(cols)} column(s)", fg="#1565c0")
        self._update_preview()

    def _update_preview(self):
        self.preview_text.config(state="normal")
        self.preview_text.delete("1.0", tk.END)
        col = self.column_var.get()
        if not col or self.df is None:
            self.preview_text.insert(tk.END, "No column selected.")
            self.preview_text.config(state="disabled")
            return
        for i, val in enumerate(self.df.head(5)[col].tolist(), start=1):
            self.preview_text.insert(tk.END, f"Row {i}:  {val}\n")
        self.preview_text.config(state="disabled")

    def convert_and_save(self):
        if self.df is None or not self.file_path:
            messagebox.showwarning("Warning", "Please select an Excel file first.")
            return
        col = self.column_var.get()
        if not col:
            messagebox.showwarning("Warning", "Please select a column to convert.")
            return

        try:
            converted_df = self.df.copy()
            converted_df[col] = converted_df[col].apply(convert_value)

            base, _ = os.path.splitext(self.file_path)
            output_path = base + "_converted.xlsx"

            # If a previous output is open in Excel, ask user to close it
            if os.path.exists(output_path):
                try:
                    with open(output_path, "a"):
                        pass
                except PermissionError:
                    messagebox.showerror(
                        "File in use",
                        f"{os.path.basename(output_path)} is open in Excel.\n"
                        f"Please close it and try again.",
                    )
                    return

            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                self.df.to_excel(writer, sheet_name="Original", index=False)
                converted_df.to_excel(writer, sheet_name="Converted", index=False)

            self.status_label.config(
                text=f"Saved: {os.path.basename(output_path)}", fg="#2e7d32")
            messagebox.showinfo(
                "Success",
                f"Conversion complete!\n\nSaved at:\n{output_path}\n\n"
                f"Sheets: Original, Converted",
            )
        except PermissionError as e:
            messagebox.showerror(
                "Permission denied",
                f"Cannot write file (is it open in Excel?):\n{e}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed:\n{e}\n\n{traceback.format_exc()}")


if __name__ == "__main__":
    root = tk.Tk()
    try:
        ttk.Style().theme_use("clam")
    except Exception:
        pass
    DevanagariToArabicApp(root)
    root.mainloop()