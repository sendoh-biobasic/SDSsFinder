import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
import os
import shutil
import re

# ---------- Code Extraction ----------
def extract_excel_code(text):
    """
    Extract first product code from Excel column R
    Examples:
    SK8253.SIZE.50PREP -> SK8253
    BS584-100 PREPS   -> BS584
    A00268.SIZE.1L    -> A00268
    ICE PACK          -> ICE
    """
    if not isinstance(text, str):
        return None

    m = re.match(r"^([A-Za-z0-9]+)", text.strip())
    return m.group(1) if m else None


def extract_filename_code(filename):
    """
    Extract first product code from filename
    Example:
    SDS.SK8253-TBS buffer.pdf -> SK8253
    """
    m = re.search(r"\.([A-Za-z0-9]+)[\.-]", filename)
    return m.group(1) if m else None


# ---------- UI Log ----------
def write_log(message):
    log_box.insert(tk.END, message + "\n")
    log_box.see(tk.END)


# ---------- Main Process ----------
def start_process():
    excel_path = excel_entry.get()
    source_dir = source_entry.get()
    target_dir = target_entry.get()

    if not excel_path or not source_dir or not target_dir:
        messagebox.showerror("Error", "Please select all paths.")
        return

    try:
        df = pd.read_excel(excel_path, sheet_name="Sheet1")
    except Exception as e:
        write_log(f"Failed to read Excel: {e}")
        return

    if df.shape[1] < 18:
        write_log("Column R not found in Excel.")
        return

    try:
        source_files = os.listdir(source_dir)
    except Exception as e:
        write_log(f"Failed to read source folder: {e}")
        return

    for row, cell in df.iloc[:, 17].items():  # Column R (0-based index)
        excel_code = extract_excel_code(cell)

        if not excel_code:
            write_log(f"Row {row + 2}: Invalid Excel value -> {cell}")
            continue

        matched = False

        for fname in source_files:
            file_code = extract_filename_code(fname)

            if file_code == excel_code:
                try:
                    shutil.copy2(
                        os.path.join(source_dir, fname),
                        os.path.join(target_dir, fname)
                    )
                    write_log(f"Copied: {fname} (Row {row + 2})")
                    matched = True
                    break
                except Exception as e:
                    write_log(f"Copy failed: {fname} -> {e}")
                    matched = True
                    break

        if not matched:
            write_log(f"Row {row + 2}: No exact match for {excel_code}")

    messagebox.showinfo("Finished", "Process completed.")


# ---------- UI Layout ----------
root = tk.Tk()
root.title("Excel Product Code File Matcher")
root.geometry("800x600")

tk.Label(root, text="Excel File").pack(anchor="w", padx=10)
excel_entry = tk.Entry(root, width=90)
excel_entry.pack(padx=10)

tk.Button(
    root,
    text="Browse",
    command=lambda: excel_entry.insert(
        0,
        filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
    )
).pack(pady=5)

tk.Label(root, text="Source Folder").pack(anchor="w", padx=10)
source_entry = tk.Entry(root, width=90)
source_entry.pack(padx=10)

tk.Button(
    root,
    text="Browse",
    command=lambda: source_entry.insert(0, filedialog.askdirectory())
).pack(pady=5)

tk.Label(root, text="Target Folder").pack(anchor="w", padx=10)
target_entry = tk.Entry(root, width=90)
target_entry.pack(padx=10)

tk.Button(
    root,
    text="Browse",
    command=lambda: target_entry.insert(0, filedialog.askdirectory())
).pack(pady=5)

tk.Button(root, text="Start", height=2, command=start_process).pack(pady=10)

log_box = scrolledtext.ScrolledText(root, height=15)
log_box.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

root.mainloop()
