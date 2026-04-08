ok now listen care fully
i have this code
import pandas as pd
import os

# Folder where your Excel files are

folder_path = r"D:\call center data 2\Dentists"

# Empty list to store data

all_data = []

# Loop through all files

for file in os.listdir(folder_path):
    if file.endswith(".csv"):
        file_path = os.path.join(folder_path, file)

        # Read CSV file
        df = pd.read_csv(file_path)
        
        # Add to list
        all_data.append(df)

if not all_data:
    print("No CSV files found in the folder!")
else:
    # Combine all data into one DataFrame
    combined_df = pd.concat(all_data, ignore_index=True)

    # Save to new Excel file
    combined_df.to_excel("combined_output.xlsx", index=False)
    print("All CSV files combined successfully!")
its for combining all the csv files and combines in to one xlxs

i want to make its gui and add features like
in gui i will drag and dop the files and it combines all the files in to one,
it detects duplicate files or data.
we can save files in directory of our own choicce
and features like this which you recmomend

Yes — you can turn this into a small desktop app.

The best fit is a Python GUI app with:

drag and drop CSV files
add files manually
remove selected files
detect duplicate files by file hash
optionally remove duplicate rows from merged data
choose save location yourself
export to .xlsx or .csv
basic log/status area
error handling for broken files

A practical choice is Tkinter plus tkinterdnd2 for drag-and-drop.

Install:

pip install pandas openpyxl tkinterdnd2

Here is a full working version:

import os
import hashlib
import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    raise ImportError(
        "tkinterdnd2 is not installed. Install it with:\n"
        "pip install tkinterdnd2"
    )

class CSVCombinerApp(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()

        self.title("CSV Combiner")
        self.geometry("900x650")
        self.minsize(850, 600)

        self.files = []
        self.file_hashes = {}

        self.create_widgets()

    def create_widgets(self):
        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill="x")

        title = ttk.Label(
            top_frame,
            text="CSV Combiner with Duplicate Detection",
            font=("Segoe UI", 16, "bold")
        )
        title.pack(anchor="w")

        subtitle = ttk.Label(
            top_frame,
            text="Drag and drop CSV files below, or add them manually."
        )
        subtitle.pack(anchor="w", pady=(2, 10))

        # Drag-drop area
        self.drop_frame = tk.Label(
            self,
            text="Drag and Drop CSV Files Here",
            relief="groove",
            bd=2,
            height=6,
            font=("Segoe UI", 12),
            bg="#f5f5f5"
        )
        self.drop_frame.pack(fill="x", padx=10, pady=5)
        self.drop_frame.drop_target_register(DND_FILES)
        self.drop_frame.dnd_bind("<<Drop>>", self.handle_drop)

        # Buttons
        btn_frame = ttk.Frame(self, padding=(10, 5))
        btn_frame.pack(fill="x")

        ttk.Button(btn_frame, text="Add Files", command=self.add_files).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Add Folder", command=self.add_folder).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Remove Selected", command=self.remove_selected).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Clear All", command=self.clear_all).pack(side="left", padx=5)

        # File list
        list_frame = ttk.LabelFrame(self, text="Selected Files", padding=10)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("name", "path", "status")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=12)
        self.tree.heading("name", text="File Name")
        self.tree.heading("path", text="Path")
        self.tree.heading("status", text="Status")

        self.tree.column("name", width=180)
        self.tree.column("path", width=500)
        self.tree.column("status", width=120)

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Options
        options_frame = ttk.LabelFrame(self, text="Options", padding=10)
        options_frame.pack(fill="x", padx=10, pady=5)

        self.remove_duplicate_rows = tk.BooleanVar(value=True)
        self.detect_duplicate_files = tk.BooleanVar(value=True)
        self.export_excel = tk.BooleanVar(value=True)

        ttk.Checkbutton(
            options_frame,
            text="Detect duplicate files by content",
            variable=self.detect_duplicate_files
        ).grid(row=0, column=0, sticky="w", padx=5, pady=3)

        ttk.Checkbutton(
            options_frame,
            text="Remove duplicate rows after merging",
            variable=self.remove_duplicate_rows
        ).grid(row=1, column=0, sticky="w", padx=5, pady=3)

        ttk.Checkbutton(
            options_frame,
            text="Export as Excel (.xlsx)  | Uncheck for CSV",
            variable=self.export_excel
        ).grid(row=2, column=0, sticky="w", padx=5, pady=3)

        # Output path
        output_frame = ttk.LabelFrame(self, text="Output", padding=10)
        output_frame.pack(fill="x", padx=10, pady=5)

        self.output_path_var = tk.StringVar()

        ttk.Entry(output_frame, textvariable=self.output_path_var).pack(side="left", fill="x", expand=True, padx=(0, 5))
        ttk.Button(output_frame, text="Choose Save Location", command=self.choose_output_path).pack(side="left")

        # Action
        action_frame = ttk.Frame(self, padding=10)
        action_frame.pack(fill="x")

        ttk.Button(
            action_frame,
            text="Combine Files",
            command=self.combine_files
        ).pack(side="left", padx=5)

        # Log area
        log_frame = ttk.LabelFrame(self, text="Log", padding=10)
        log_frame.pack(fill="both", expand=False, padx=10, pady=5)

        self.log_text = ScrolledText(log_frame, height=8, wrap="word")
        self.log_text.pack(fill="both", expand=True)

    def log(self, message):
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")

    def normalize_paths(self, dropped_data):
        # Handles paths from drag-drop
        files = self.tk.splitlist(dropped_data)
        clean_files = []
        for f in files:
            f = f.strip().strip("{").strip("}")
            if os.path.isfile(f) and f.lower().endswith(".csv"):
                clean_files.append(f)
        return clean_files

    def file_hash(self, filepath):
        hasher = hashlib.md5()
        with open(filepath, "rb") as f:
            while chunk := f.read(8192):
                hasher.update(chunk)
        return hasher.hexdigest()

    def add_file_to_list(self, filepath):
        filepath = os.path.abspath(filepath)

        if filepath in self.files:
            self.log(f"Skipped already added file: {filepath}")
            return

        status = "Ready"

        if self.detect_duplicate_files.get():
            try:
                f_hash = self.file_hash(filepath)
                if f_hash in self.file_hashes:
                    status = "Duplicate File"
                    self.log(f"Duplicate file detected: {filepath}")
                else:
                    self.file_hashes[f_hash] = filepath
            except Exception as e:
                status = "Hash Error"
                self.log(f"Could not hash file {filepath}: {e}")

        self.files.append(filepath)
        self.tree.insert(
            "",
            "end",
            values=(os.path.basename(filepath), filepath, status)
        )

    def handle_drop(self, event):
        files = self.normalize_paths(event.data)
        if not files:
            self.log("No valid CSV files dropped.")
            return

        for filepath in files:
            self.add_file_to_list(filepath)

        self.log(f"Added {len(files)} dropped file(s).")

    def add_files(self):
        filepaths = filedialog.askopenfilenames(
            title="Select CSV Files",
            filetypes=[("CSV files", "*.csv")]
        )
        for filepath in filepaths:
            self.add_file_to_list(filepath)

        if filepaths:
            self.log(f"Added {len(filepaths)} file(s).")

    def add_folder(self):
        folder = filedialog.askdirectory(title="Select Folder")
        if not folder:
            return

        added = 0
        for file in os.listdir(folder):
            filepath = os.path.join(folder, file)
            if os.path.isfile(filepath) and file.lower().endswith(".csv"):
                self.add_file_to_list(filepath)
                added += 1

        self.log(f"Scanned folder and added {added} CSV file(s).")

    def remove_selected(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("Info", "Please select file(s) to remove.")
            return

        selected_paths = []
        for item in selected:
            values = self.tree.item(item, "values")
            if values:
                selected_paths.append(values[1])

        for item in selected:
            self.tree.delete(item)

        self.files = [f for f in self.files if f not in selected_paths]
        self.rebuild_hashes()
        self.log(f"Removed {len(selected_paths)} file(s).")

    def clear_all(self):
        self.tree.delete(*self.tree.get_children())
        self.files.clear()
        self.file_hashes.clear()
        self.log("Cleared all files.")

    def rebuild_hashes(self):
        self.file_hashes.clear()
        if not self.detect_duplicate_files.get():
            return

        for filepath in self.files:
            try:
                f_hash = self.file_hash(filepath)
                if f_hash not in self.file_hashes:
                    self.file_hashes[f_hash] = filepath
            except Exception:
                pass

    def choose_output_path(self):
        default_ext = ".xlsx" if self.export_excel.get() else ".csv"
        filetypes = [("Excel file", "*.xlsx")] if self.export_excel.get() else [("CSV file", "*.csv")]

        path = filedialog.asksaveasfilename(
            title="Save Combined File",
            defaultextension=default_ext,
            filetypes=filetypes
        )
        if path:
            self.output_path_var.set(path)

    def read_csv_safely(self, filepath):
        encodings_to_try = ["utf-8", "utf-8-sig", "latin1", "cp1252"]
        last_error = None

        for enc in encodings_to_try:
            try:
                return pd.read_csv(filepath, encoding=enc)
            except Exception as e:
                last_error = e

        raise last_error

    def combine_files(self):
        if not self.files:
            messagebox.showwarning("Warning", "No CSV files selected.")
            return

        output_path = self.output_path_var.get().strip()
        if not output_path:
            messagebox.showwarning("Warning", "Please choose an output save location.")
            return

        all_data = []
        processed_files = 0
        skipped_duplicates = 0

        # Duplicate file hashes to skip true duplicate files during combine
        seen_hashes = set()

        for filepath in self.files:
            try:
                if self.detect_duplicate_files.get():
                    f_hash = self.file_hash(filepath)
                    if f_hash in seen_hashes:
                        skipped_duplicates += 1
                        self.log(f"Skipped duplicate file during merge: {filepath}")
                        continue
                    seen_hashes.add(f_hash)

                df = self.read_csv_safely(filepath)
                df["Source_File"] = os.path.basename(filepath)
                all_data.append(df)
                processed_files += 1
                self.log(f"Loaded: {filepath}")

            except Exception as e:
                self.log(f"Error reading {filepath}: {e}")

        if not all_data:
            messagebox.showerror("Error", "No valid CSV data could be loaded.")
            return

        try:
            combined_df = pd.concat(all_data, ignore_index=True)

            original_rows = len(combined_df)
            removed_rows = 0

            if self.remove_duplicate_rows.get():
                combined_df = combined_df.drop_duplicates()
                removed_rows = original_rows - len(combined_df)

            if self.export_excel.get():
                if not output_path.lower().endswith(".xlsx"):
                    output_path += ".xlsx"
                combined_df.to_excel(output_path, index=False)
            else:
                if not output_path.lower().endswith(".csv"):
                    output_path += ".csv"
                combined_df.to_csv(output_path, index=False)

            summary = (
                f"Files processed: {processed_files}\n"
                f"Duplicate files skipped: {skipped_duplicates}\n"
                f"Rows removed as duplicate data: {removed_rows}\n"
                f"Final rows: {len(combined_df)}\n"
                f"Saved to: {output_path}"
            )

            self.log("=== COMBINE COMPLETE ===")
            self.log(summary)
            messagebox.showinfo("Success", summary)

        except Exception as e:
            messagebox.showerror("Error", f"Failed to combine files:\n{e}")
            self.log(f"Combine failed: {e}")

if __name__ == "__main__":
    app = CSVCombinerApp()
    app.mainloop()
What this version adds

It already includes the main features you asked for:

drag and drop
manual file picker
folder import
duplicate file detection
duplicate row removal
save anywhere you want
Excel or CSV export
source file column so you know which row came from which file
encoding fallback for messy CSV files
Features I recommend adding next

These would make the tool much better in real use:

Column mismatch handling
Some CSVs may have different column names. Add:
auto-align columns
warn about missing columns
preview mismatched headers before merging
Preview before save
Show:
total files
total rows
duplicate rows count
detected columns
Duplicate detection options
Give choices:
duplicate file by exact file content
duplicate row by all columns
duplicate row by selected columns only, like Phone or Email
Progress bar
Useful when merging many large files.
Error report export
Save failed files into a log text file.
Sheet name option
When exporting Excel, let user choose the sheet name.
Merge mode choices
append all rows
remove duplicates
keep newest row only
group by selected key
Remember last save folder
Makes repeated use easier.
Dark mode / cleaner UI
For a more professional look.
Build as EXE
So you can run it without opening Python.
Important note about drag-and-drop

Normal Tkinter does not support drag-and-drop by itself. That is why this code uses:

from tkinterdnd2 import DND_FILES, TkinterDnD
If you want an EXE

After testing, convert it with:

pip install pyinstaller
pyinstaller --onefile --windowed your_script_name.py
Best upgrade path

If you want a more modern-looking app, I recommend one of these:

CustomTkinter for a nicer desktop look
PySide6 if you want a professional-quality GUI
Tkinter if you want it simple and easy

For your case, I would suggest:

keep backend in pandas
use CustomTkinter
keep tkinterdnd2 for drag-drop
later make .exe

I can also turn this into a clean modern GUI version with better styling, progress bar, preview table, and duplicate options in one complete script.
