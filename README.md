# Devanagari → Arabic Digit Converter

A simple Windows GUI tool that converts **Devanagari digits (०१२३४५६७८९)** to **Arabic digits (0123456789)** inside an Excel file, while preserving the original data.

---

## ✨ Features

- 🖥️ Clean Tkinter GUI — no command-line knowledge needed
- 📂 Upload any `.xlsx`, `.xlsm`, or `.xls` file
- 🔎 Auto-detects the column containing Devanagari digits (you can override it)
- 👀 Live preview of the first 5 rows of the selected column
- 📄 Output Excel file contains **two sheets**:
  - **Original** – untouched data
  - **Converted** – same data with Devanagari digits translated to Arabic
- 🧠 Works on mixed strings too — e.g. `क्रम २३८३४३८०` → `क्रम 23834380`
- 🛡️ Safe handling of empty cells, numbers, and non-string values

---

## 📋 Requirements

- **OS:** Windows 10 / 11 (also works on Linux & macOS)
- **Python:** 3.8 or newer
- **Python packages:**

| Package | Purpose |
|---|---|
| `pandas` | Reading & writing Excel files |
| `openpyxl` | `.xlsx` / `.xlsm` engine |
| `xlrd` | `.xls` (legacy Excel) engine — *optional* |
| `tkinter` | GUI (bundled with Python on Windows) |

---

## 🚀 Installation

### Step 1 — Install Python (Windows)

1. Download from https://www.python.org/downloads/
2. During installation, **check the box "Add Python to PATH"**
3. Verify by opening **Command Prompt** (`Win + R` → `cmd`) and running:

```cmd
py --version
```

### Step 2 — Install dependencies

In **Command Prompt** (not bash — bash is not available on Windows by default):

```cmd
py -m pip install pandas openpyxl xlrd
```

> If `py` is not recognized, try `python -m pip install pandas openpyxl xlrd`.

---

## ▶️ Usage

1. Save the script as `convert_digits.py`.
2. Open **Command Prompt** and navigate to the folder:

```cmd
cd C:\path\to\folder
```

3. Run the app:

```cmd
py convert_digits.py
```

   Or simply **double-click** `convert_digits.py`.

4. In the GUI:

   | Step | Action |
   |---|---|
   | 1 | Click **Browse…** and pick your Excel file |
   | 2 | Choose the column with Devanagari digits (auto-selected if detected) |
   | 3 | Preview the first 5 rows to confirm |
   | 4 | Click **Convert & Save Excel** |

5. Output file is saved next to the original as:

```
<yourfile>_converted.xlsx
```

It contains two sheets: **Original** and **Converted**.

---

## 🧪 Example

**Input column:**

```
२३८३४३८०
१९४३४५८७
२३६८६३७२
२३५०५४
२०८१२७३१
```

**Output column (Converted sheet):**

```
23834380
19434587
23686372
235054
20812731
```

---

## 🛠️ Troubleshooting

| Problem | Solution |
|---|---|
| `'bash' is not recognized` | You ran a Linux bash command. Use **cmd** or **PowerShell** on Windows. |
| `'pip' is not recognized` | Use `py -m pip install ...` or reinstall Python with **"Add to PATH"** checked. |
| `ModuleNotFoundError: pandas` | Run `py -m pip install pandas openpyxl` |
| `ModuleNotFoundError: xlrd` | Old `.xls` file → `py -m pip install xlrd`, or save as `.xlsx` |
| `PermissionError` on save | Close `_converted.xlsx` in Excel before converting again |
| Double-click does nothing | Right-click the `.py` file → **Open with** → Python, or run `py convert_digits.py` from cmd |

---

## 📁 Project Structure

```
convert_digits.py      # Main application (GUI + conversion logic)
README.md              # This file
```

---

## 🧑‍💻 How It Works (Technical)

- The conversion uses `str.maketrans('०१२३४५६७८९', '0123456789')` and `str.translate()`, which maps each character individually — so mixed text is handled safely.
- Excel reading/writing is done with **pandas** (`read_excel` / `to_excel`), using `openpyxl` for modern formats and `xlrd` for legacy `.xls`.
- The GUI is built with **Tkinter**, using `ttk.Combobox` for column selection and a `Text` widget for the preview.

---

## 📜 License

This project is free to use and modify for personal and educational purposes.

---

**Developed by Bibek Rai.**
