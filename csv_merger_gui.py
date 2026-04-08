import os
import hashlib
import pandas as pd
import customtkinter as ctk
from tkinter import messagebox, filedialog
from tkinterdnd2 import DND_FILES, TkinterDnD

# Set appearance and color theme
ctk.set_appearance_mode("System")  # Modes: "System" (standard), "Dark", "Light"
ctk.set_default_color_theme("blue")  # Themes: "blue" (standard), "green", "dark-blue"

class App(ctk.CTk, TkinterDnD.DnDWrapper):
    def __init__(self):
        super().__init__()
        
        # Robust TkinterDnD Initialization
        self.TkinterDnD_Loaded = False
        try:
            # The _require method is the standard way to initialize 
            # the extension on an existing window in this version.
            self.TkdndVersion = TkinterDnD._require(self)
            self.TkinterDnD_Loaded = True
            print(f"DEBUG: TkinterDnD loaded successfully (Version: {self.TkdndVersion})")
        except Exception as e:
            print(f"DEBUG: Failed to load TkinterDnD: {e}")
            self.TkinterDnD_Loaded = False

        self.title("CSV & XLSX Merger Pro")
        self.geometry(f"{1100}x700")

        # Data State
        self.files_list = []
        self.file_hashes = {}

        # Configure Grid Layout
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # --- Sidebar ---
        self.sidebar_frame = ctk.CTkFrame(self, width=200, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, rowspan=4, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(4, weight=1)

        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="Merger Pro", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))

        self.appearance_mode_label = ctk.CTkLabel(self.sidebar_frame, text="Appearance Mode:", anchor="w")
        self.appearance_mode_label.grid(row=5, column=0, padx=20, pady=(10, 0))
        self.appearance_mode_optionemenu = ctk.CTkOptionMenu(self.sidebar_frame, values=["Light", "Dark", "System"],
                                                                       command=self.change_appearance_mode_event)
        self.appearance_mode_optionemenu.grid(row=6, column=0, padx=20, pady=(10, 10))
        self.appearance_mode_optionemenu.set("System")

        self.dup_row_var = ctk.BooleanVar(value=True)
        self.dup_row_switch = ctk.CTkSwitch(self.sidebar_frame, text="Remove Duplicate Rows", variable=self.dup_row_var)
        self.dup_row_switch.grid(row=1, column=0, padx=20, pady=10, sticky="w")

        self.dup_file_var = ctk.BooleanVar(value=True)
        self.dup_file_switch = ctk.CTkSwitch(self.sidebar_frame, text="Auto-Detect Duplicate Files", variable=self.dup_file_var)
        self.dup_file_switch.grid(row=2, column=0, padx=20, pady=10, sticky="w")

        # --- Main Layout ---
        self.main_frame = ctk.CTkFrame(self, corner_radius=10)
        self.main_frame.grid(row=0, column=1, padx=(20, 20), pady=(20, 20), sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(1, weight=1)

        # Drop Zone
        self.drop_label = ctk.CTkLabel(self.main_frame, text="Drag & Drop CSV / XLSX Files Here", 
                                       height=150, fg_color=("gray85", "gray25"), corner_radius=10)
        self.drop_label.grid(row=0, column=0, padx=20, pady=20, sticky="nsew")
        
        # Registration for Drag and Drop
        if self.TkinterDnD_Loaded:
            # Register the main label
            self.drop_label.drop_target_register(DND_FILES)
            self.drop_label.dnd_bind('<<Drop>>', self.on_drop)
            self.drop_label.dnd_bind('<<DragEnter>>', self.on_drag_enter)
            self.drop_label.dnd_bind('<<DragLeave>>', self.on_drag_leave)
            
            # ALSO register the internal canvas of the CTkLabel 
            # (Sometimes CustomTkinter hides the event from the parent)
            try:
                self.drop_label._canvas.drop_target_register(DND_FILES)
                self.drop_label._canvas.dnd_bind('<<Drop>>', self.on_drop)
                self.drop_label._canvas.dnd_bind('<<DragEnter>>', self.on_drag_enter)
                self.drop_label._canvas.dnd_bind('<<DragLeave>>', self.on_drag_leave)
                print("DEBUG: Drop zone internal registration successful.")
            except AttributeError:
                print("DEBUG: Warning - Could not register internal canvas.")
        else:
            print("DEBUG: Drop zone registration skipped - TkinterDnD not loaded.")

        # File List Scrollable Frame
        self.scrollable_frame = ctk.CTkScrollableFrame(self.main_frame, label_text="Selected Files")
        self.scrollable_frame.grid(row=1, column=0, padx=20, pady=(0, 20), sticky="nsew")
        self.scrollable_frame.grid_columnconfigure(0, weight=1)
        self.file_entry_widgets = []

        # --- Footer Actions ---
        self.footer_frame = ctk.CTkFrame(self, height=60)
        self.footer_frame.grid(row=1, column=1, padx=20, pady=(0, 20), sticky="ew")
        self.footer_frame.grid_columnconfigure(0, weight=1)

        self.btn_add = ctk.CTkButton(self.footer_frame, text="Add Files Manually", command=self.add_files_event)
        self.btn_add.grid(row=0, column=1, padx=10, pady=10)

        self.btn_clear = ctk.CTkButton(self.footer_frame, text="Clear List", fg_color="#A33333", hover_color="#802828", text_color="white", command=self.clear_list_event)
        self.btn_clear.grid(row=0, column=2, padx=10, pady=10)

        self.btn_merge = ctk.CTkButton(self.footer_frame, text="Merge & Save", fg_color="#1f538d", hover_color="#14375e", command=self.merge_event)
        self.btn_merge.grid(row=0, column=3, padx=10, pady=10)

        # --- Log Console ---
        self.textbox = ctk.CTkTextbox(self, height=150)
        self.textbox.grid(row=2, column=1, padx=20, pady=(0, 20), sticky="nsew")
        self.log("System Ready. Add files to begin.")

    def log(self, message):
        self.textbox.insert("end", f"> {message}\n")
        self.textbox.see("end")

    def on_drop(self, event):
        print(f"DEBUG: Drop event detected! Data: {event.data}")
        self.drop_label.configure(fg_color=("gray85", "gray25"))  # Reset color
        if event.data:
            files = self.parse_drop_files(event.data)
            self.process_added_files(files)

    def on_drag_enter(self, event):
        print("DEBUG: Drag Enter detected.")
        self.drop_label.configure(fg_color=("gray75", "gray35"))  # Highlight color
        return event.action

    def on_drag_leave(self, event):
        print("DEBUG: Drag Leave detected.")
        self.drop_label.configure(fg_color=("gray85", "gray25"))  # Reset color
        return event.action

    def parse_drop_files(self, data):
        # Using Tcl's splitlist is the most robust way to handle 
        # Windows paths with spaces and braces
        try:
            return self.tk.splitlist(data)
        except Exception as e:
            self.log(f"Parsing error: {e}")
            # Fallback to simple split if splitlist fails
            return data.split()

    def process_added_files(self, paths):
        for path in paths:
            if path.lower().endswith(('.csv', '.xlsx', '.xls')):
                self.add_file_to_state(path)
            else:
                self.log(f"Skipped non-supported file: {os.path.basename(path)}")
        self.refresh_file_list_ui()

    def add_file_to_state(self, path):
        if path in [f['path'] for f in self.files_list]:
            self.log(f"File already in list: {os.path.basename(path)}")
            return

        status = "Ready"
        # Duplicate detection (file level)
        if self.dup_file_var.get():
            f_hash = self.get_file_hash(path)
            if f_hash in self.file_hashes:
                status = "Duplicate Content"
                self.log(f"Warning: {os.path.basename(path)} has same content as {os.path.basename(self.file_hashes[f_hash])}")
            else:
                self.file_hashes[f_hash] = path

        self.files_list.append({'path': path, 'status': status})
        self.log(f"Added: {os.path.basename(path)}")

    def get_file_hash(self, path):
        hasher = hashlib.md5()
        with open(path, 'rb') as f:
            buf = f.read(65536)
            while len(buf) > 0:
                hasher.update(buf)
                buf = f.read(65536)
        return hasher.hexdigest()

    def refresh_file_list_ui(self):
        for widget in self.file_entry_widgets:
            widget.destroy()
        self.file_entry_widgets = []

        for i, file_obj in enumerate(self.files_list):
            name = os.path.basename(file_obj['path'])
            status = file_obj['status']
            
            row_frame = ctk.CTkFrame(self.scrollable_frame, fg_color="transparent")
            row_frame.grid(row=i, column=0, padx=5, pady=2, sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            lbl_name = ctk.CTkLabel(row_frame, text=name, anchor="w")
            lbl_name.grid(row=0, column=0, padx=10, sticky="w")

            lbl_status = ctk.CTkLabel(row_frame, text=status, font=ctk.CTkFont(size=10), 
                                      text_color="orange" if "Duplicate" in status else "green")
            lbl_status.grid(row=0, column=1, padx=10)

            btn_del = ctk.CTkButton(row_frame, text="✖", width=30, height=24, fg_color="gray30", 
                                    hover_color="red", command=lambda p=file_obj['path']: self.remove_file(p))
            btn_del.grid(row=0, column=2, padx=5)
            
            self.file_entry_widgets.append(row_frame)

    def remove_file(self, path):
        self.files_list = [f for f in self.files_list if f['path'] != path]
        # Rebuild hashes
        self.file_hashes = {}
        for f in self.files_list:
            if self.dup_file_var.get():
                h = self.get_file_hash(f['path'])
                if h not in self.file_hashes:
                    self.file_hashes[h] = f['path']
        self.refresh_file_list_ui()

    def add_files_event(self):
        paths = filedialog.askopenfilenames(filetypes=[("Data files", "*.csv *.xlsx *.xls")])
        if paths:
            self.process_added_files(paths)

    def clear_list_event(self):
        self.files_list = []
        self.file_hashes = {}
        self.refresh_file_list_ui()
        self.log("List cleared.")

    def change_appearance_mode_event(self, new_appearance_mode: str):
        ctk.set_appearance_mode(new_appearance_mode)

    def merge_event(self):
        if not self.files_list:
            messagebox.showwarning("Empty List", "Please add some files first!")
            return

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx"), ("CSV (Comma delimited)", "*.csv")]
        )
        
        if not save_path:
            return

        self.log(f"Starting merge into: {os.path.basename(save_path)}...")
        
        try:
            combined_data = []
            for file_obj in self.files_list:
                path = file_obj['path']
                ext = path.lower().split('.')[-1]
                
                self.log(f"Processing {os.path.basename(path)}...")
                
                if ext == 'csv':
                    # Try different encodings
                    df = None
                    for enc in ['utf-8', 'latin1', 'cp1252', 'utf-8-sig']:
                        try:
                            df = pd.read_csv(path, encoding=enc)
                            break
                        except:
                            continue
                    if df is None:
                        raise ValueError(f"Could not read CSV {path} with common encodings.")
                else:
                    df = pd.read_excel(path)

                df['Source_File'] = os.path.basename(path)
                combined_data.append(df)

            final_df = pd.concat(combined_data, ignore_index=True, sort=False)

            if self.dup_row_var.get():
                orig_len = len(final_df)
                final_df = final_df.drop_duplicates(subset=[c for c in final_df.columns if c != 'Source_File'])
                removed = orig_len - len(final_df)
                self.log(f"Removed {removed} duplicate rows.")

            if save_path.lower().endswith('.xlsx'):
                final_df.to_excel(save_path, index=False)
            else:
                final_df.to_csv(save_path, index=False)

            self.log("✅ Merge successful!")
            messagebox.showinfo("Success", f"Files merged successfully!\n\nLocation: {save_path}")

        except Exception as e:
            self.log(f"❌ Error: {str(e)}")
            messagebox.showerror("Merge Failed", f"An error occurred during merging:\n{str(e)}")

if __name__ == "__main__":
    # Custom wrapper for TkinterDnD with CustomTkinter
    # We need to use the TkinterDnD.Tk() as the root for dnd support
    class AppDnD(TkinterDnD.Tk):
        def __init__(self):
            super().__init__()
            # Withdraw the root, we will use a CTk top level or just host CTk widgets on this root
            # Actually, the most reliable way is to let App inherit from ctk.CTk and TkinterDnD.DnDWrapper

            # Let's try the combined approach
            pass

    # The issue with CTK + TkinterDnD is the root. 
    # Let's use a simpler wrapper.
    app = App()
    app.mainloop()
