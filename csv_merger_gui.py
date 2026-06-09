import os
import re
import hashlib
from collections import Counter
from typing import Optional, List, Set

import pandas as pd
import customtkinter as ctk
from tkinter import messagebox, filedialog

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _TKDND_AVAILABLE = True
except ImportError:
    DND_FILES = None  # type: ignore
    TkinterDnD = None  # type: ignore
    _TKDND_AVAILABLE = False

# US states: abbreviation -> canonical full name (for parsing & display)
US_STATE_BY_ABBR = {
    "AL": "Alabama", "AK": "Alaska", "AZ": "Arizona", "AR": "Arkansas", "CA": "California",
    "CO": "Colorado", "CT": "Connecticut", "DE": "Delaware", "FL": "Florida", "GA": "Georgia",
    "HI": "Hawaii", "ID": "Idaho", "IL": "Illinois", "IN": "Indiana", "IA": "Iowa",
    "KS": "Kansas", "KY": "Kentucky", "LA": "Louisiana", "ME": "Maine", "MD": "Maryland",
    "MA": "Massachusetts", "MI": "Michigan", "MN": "Minnesota", "MS": "Mississippi", "MO": "Missouri",
    "MT": "Montana", "NE": "Nebraska", "NV": "Nevada", "NH": "New Hampshire", "NJ": "New Jersey",
    "NM": "New Mexico", "NY": "New York", "NC": "North Carolina", "ND": "North Dakota", "OH": "Ohio",
    "OK": "Oklahoma", "OR": "Oregon", "PA": "Pennsylvania", "RI": "Rhode Island", "SC": "South Carolina",
    "SD": "South Dakota", "TN": "Tennessee", "TX": "Texas", "UT": "Utah", "VT": "Vermont",
    "VA": "Virginia", "WA": "Washington", "WV": "West Virginia", "WI": "Wisconsin", "WY": "Wyoming",
    "DC": "District of Columbia",
    "PR": "Puerto Rico", "VI": "U.S. Virgin Islands", "GU": "Guam",
}
_US_STATE_NAMES_SORTED = sorted(US_STATE_BY_ABBR.values(), key=len, reverse=True)
# Typical Google Maps / USPS style: "City, IL 60031" or "..., IL 60031, United States"
_STATE_ZIP_RE = re.compile(r"\b([A-Z]{2})\s+\d{5}(?:-\d{4})?\b", re.IGNORECASE)
# "..., CA," / "..., CA , United" / line ends with ", CA" (abbrev without ZIP)
_ABBR_AFTER_COMMA_RE = re.compile(
    r",\s*([A-Za-z]{2})\s*(?:,|\.?\s*,|\s+United\b|\s+USA\b|\s*$|\s+(?:19|20)\d{2}\b)",
    re.IGNORECASE,
)


def _state_abbr_from_short_form(s: str) -> Optional[str]:
    """
    Detect US state by 2-letter abbreviation when not followed by ZIP.
    Handles e.g. "Los Angeles, CA, USA", "Portland, OR", "Suite 1, TX, United States".
    Uses the last matching ", XX," / ", XX " segment where XX is a valid state code.
    """
    s_norm = s.replace("\n", " ").strip()
    # 1) ST + ZIP already handled in caller; try abbreviation-with-comma / before United / end
    for m in reversed(list(_ABBR_AFTER_COMMA_RE.finditer(s_norm))):
        abbr = m.group(1).upper()
        if abbr in US_STATE_BY_ABBR:
            return abbr
    # 2) Last ", ST," with exactly two letters (state between commas)
    comma_abbr = re.compile(r",\s*([A-Za-z]{2})\s*,", re.IGNORECASE)
    for m in reversed(list(comma_abbr.finditer(s_norm))):
        abbr = m.group(1).upper()
        if abbr in US_STATE_BY_ABBR:
            return abbr
    # 3) ", ST" at end of string (no trailing comma), e.g. "... Portland, OR"
    end_abbr = re.compile(r",\s*([A-Za-z]{2})\s*$", re.IGNORECASE)
    m = end_abbr.search(s_norm)
    if m:
        abbr = m.group(1).upper()
        if abbr in US_STATE_BY_ABBR:
            return abbr
    # 4) Word-like ST preceded by comma or start segment: rare " Address: CA "
    # Only accept if the pair is a known abbreviation (avoids most false positives)
    for m in reversed(list(re.finditer(r",\s*\b([A-Z]{2})\b(?=\s*[,\.]|$)", s_norm, re.IGNORECASE))):
        abbr = m.group(1).upper()
        if abbr in US_STATE_BY_ABBR:
            return abbr
    return None


def find_address_column(columns: List) -> Optional[str]:
    if not columns:
        return None
    norm = []
    for c in columns:
        if c is None or (isinstance(c, float) and pd.isna(c)):
            continue
        norm.append(str(c).strip())
    lower_map = {c.lower(): c for c in norm}
    for key in (
        "address", "full address", "location", "street address", "mailing address",
        "addr", "full_address", "street",
    ):
        if key in lower_map:
            return lower_map[key]
    for c in norm:
        if "address" in c.lower():
            return c
    return None


def detect_state_from_address(text) -> Optional[str]:
    """Return canonical full state name, or None if unknown."""
    if text is None:
        return None
    try:
        if isinstance(text, float) and pd.isna(text):
            return None
    except Exception:
        pass
    s = str(text).strip()
    if not s:
        return None
    m = _STATE_ZIP_RE.search(s)
    if m:
        abbr = m.group(1).upper()
        if abbr in US_STATE_BY_ABBR:
            return US_STATE_BY_ABBR[abbr]
    # Two-letter state without ZIP: ", CA,", ", CA United", ", OR", etc.
    abbr_only = _state_abbr_from_short_form(s)
    if abbr_only:
        return US_STATE_BY_ABBR[abbr_only]
    s_clean = s.replace("\n", " ")
    for name in _US_STATE_NAMES_SORTED:
        if re.search(r"(?<![A-Za-z])" + re.escape(name) + r"(?![A-Za-z])", s_clean, re.IGNORECASE):
            return name
    return None


def _read_csv_skip_bad_lines(path: str, encoding: str) -> pd.DataFrame:
    """Python engine skips ragged rows (extra commas in unquoted fields). No low_memory."""
    try:
        return pd.read_csv(path, encoding=encoding, engine="python", on_bad_lines="skip")
    except TypeError:
        return pd.read_csv(
            path,
            encoding=encoding,
            engine="python",
            error_bad_lines=False,
            warn_bad_lines=False,
        )


def read_csv_flexible(path: str) -> pd.DataFrame:
    """
    Read messy CSVs: try several encodings with the fast parser, then the same
    encodings with python engine + skip malformed rows (ragged columns / bad lines).
    """
    encodings = (
        "utf-8-sig",
        "utf-8",
        "cp1252",
        "iso-8859-1",
        "latin1",
        "cp437",
    )
    last_error: Optional[Exception] = None
    for enc in encodings:
        try:
            return pd.read_csv(path, encoding=enc, low_memory=False)
        except Exception as e:
            last_error = e
            try:
                return _read_csv_skip_bad_lines(path, enc)
            except Exception as e2:
                last_error = e2

    try:
        return pd.read_csv(
            path,
            encoding="utf-8",
            encoding_errors="replace",
            low_memory=False,
        )
    except TypeError:
        pass
    except Exception as e:
        last_error = e
        try:
            return _read_csv_skip_bad_lines(path, "utf-8")
        except Exception as e2:
            last_error = e2

    raise ValueError(
        f"Could not read CSV {path}. Last error: {last_error}"
    )


_US_STATE_NAME_LOWER = {name.lower(): name for name in US_STATE_BY_ABBR.values()}


def read_file_headers(path: str) -> List[str]:
    """Read column names only (fast)."""
    ext = path.lower().split(".")[-1]
    if ext == "csv":
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
            try:
                df = pd.read_csv(path, nrows=0, encoding=enc)
                return [str(c).strip() for c in df.columns]
            except Exception:
                continue
        df = pd.read_csv(path, nrows=0, encoding="latin1", engine="python")
    else:
        df = pd.read_excel(path, nrows=0)
    return [str(c).strip() for c in df.columns]


def collect_column_headers(paths: List[str]) -> List[str]:
    """Union of all column headers across files, sorted."""
    seen: Set[str] = set()
    for path in paths:
        try:
            for h in read_file_headers(path):
                if h:
                    seen.add(h)
        except Exception:
            continue
    return sorted(seen, key=str.lower)


def resolve_column_name(columns: List, selected: str) -> Optional[str]:
    """Case-insensitive match of selected header to actual DataFrame column."""
    if not selected or not columns:
        return None
    sel = selected.strip().lower()
    for c in columns:
        if c is None or (isinstance(c, float) and pd.isna(c)):
            continue
        if str(c).strip().lower() == sel:
            return str(c).strip()
    return None


def is_state_like_column(name: str) -> bool:
    n = name.strip().lower()
    return n in (
        "state", "st", "us state", "state code", "state abbreviation",
        "state abbr", "state/province", "province",
    ) or n.endswith(" state")


def is_address_like_column(name: str) -> bool:
    n = name.strip().lower()
    if n in (
        "address", "full address", "location", "street address",
        "mailing address", "addr", "full_address", "street",
    ):
        return True
    return "address" in n


def normalize_state_cell(value) -> Optional[str]:
    """Map IL / Illinois -> canonical full name; None if empty/unrecognized."""
    if value is None:
        return None
    try:
        if isinstance(value, float) and pd.isna(value):
            return None
    except Exception:
        pass
    s = str(value).strip()
    if not s:
        return None
    upper = s.upper()
    if upper in US_STATE_BY_ABBR:
        return US_STATE_BY_ABBR[upper]
    lower = s.lower()
    if lower in _US_STATE_NAME_LOWER:
        return _US_STATE_NAME_LOWER[lower]
    return None


def group_key_from_cell(value, column_name: str) -> str:
    """
    Bucket label for counting / export buttons.
    State column: IL -> Illinois. Address column: parse text. Else: raw trimmed value.
    """
    if value is None:
        return "Unknown"
    try:
        if isinstance(value, float) and pd.isna(value):
            return "Unknown"
    except Exception:
        pass
    s = str(value).strip()
    if not s:
        return "Unknown"

    if is_address_like_column(column_name):
        st = detect_state_from_address(s)
        return st if st else "Unknown"

    if is_state_like_column(column_name):
        canonical = normalize_state_cell(s)
        return canonical if canonical else "Unknown"

    return s


def cell_matches_group_key(value, group_key: str, column_name: str) -> bool:
    return group_key_from_cell(value, column_name) == group_key


def _row_lookup(row: pd.Series, *names: str) -> Optional[str]:
    """Get first matching column value from a row (case-insensitive header)."""
    lower_map = {str(c).strip().lower(): c for c in row.index}
    for name in names:
        col = lower_map.get(name.lower())
        if col is None:
            continue
        val = row[col]
        try:
            if isinstance(val, float) and pd.isna(val):
                continue
        except Exception:
            pass
        s = str(val).strip()
        if s and s.lower() != "nan":
            return s
    return None


def group_key_from_row(row: pd.Series, column_name: str) -> str:
    """
    Group key from the chosen column; for State column, fall back to a full-address
    string (street + city + state + zip) when the State cell is empty or unrecognized.
    """
    col_actual = None
    for c in row.index:
        if str(c).strip().lower() == column_name.strip().lower():
            col_actual = c
            break
    val = row[col_actual] if col_actual is not None else None
    key = group_key_from_cell(val, column_name)
    if key != "Unknown" or not is_state_like_column(column_name):
        return key

    parts = []
    for piece in (
        _row_lookup(row, "Street Address", "Address", "Full Address", "Location"),
        _row_lookup(row, "City"),
        _row_lookup(row, "State", "St"),
        _row_lookup(row, "Zip Code", "Zip", "Postal Code"),
    ):
        if piece and (not parts or piece != parts[-1]):
            parts.append(piece)
    if parts:
        st = detect_state_from_address(", ".join(parts))
        if st:
            return st
    return "Unknown"


def row_matches_group_key(row: pd.Series, group_key: str, column_name: str) -> bool:
    return group_key_from_row(row, column_name) == group_key


def sanitize_filename_part(name: str) -> str:
    s = re.sub(r"[^\w\- ]+", "", str(name)).strip()
    return s.replace(" ", "_") or "export"


# Set appearance and color theme
ctk.set_appearance_mode("Dark")  # Professional looking default
ctk.set_default_color_theme("blue")

# Constants for design
COLOR_OBSIDIAN = ("#f2f2f2", "#1a1a1a")
COLOR_SAPPHIRE = "#1f538d"
COLOR_SAPPHIRE_HOVER = "#2d72c4"
COLOR_RED = "#A33333"
COLOR_RED_HOVER = "#802828"

if _TKDND_AVAILABLE:
    class _AppBase(ctk.CTk, TkinterDnD.DnDWrapper):
        pass
else:
    class _AppBase(ctk.CTk):
        pass


class App(_AppBase):
    def __init__(self):
        super().__init__()

        self.TkinterDnD_Loaded = False
        if _TKDND_AVAILABLE:
            try:
                import tkinterdnd2
                self.TkdndVersion = tkinterdnd2.TkinterDnD._require(self)
                self.TkinterDnD_Loaded = True
            except Exception:
                self.TkinterDnD_Loaded = False

        self.title("CSV & XLSX Merger Pro")
        self.geometry("1280x820")
        self.minsize(1000, 640)

        # Animation state
        self.pulse_count = 0
        self.is_dragging = False

        # Data State
        self.files_list = []
        self.file_hashes = {}
        self.state_counts: Counter = Counter()
        self.state_button_widgets = []
        self.available_columns: List[str] = []
        self._column_menu_placeholder = "(add files first)"
        self.last_added_folder: Optional[str] = None

        # Configure Grid Layout
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=0)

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
        self.main_frame = ctk.CTkFrame(self, corner_radius=15, fg_color="transparent")
        self.main_frame.grid(row=0, column=1, padx=(20, 20), pady=(20, 20), sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=2)
        self.main_frame.grid_columnconfigure(1, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=0)
        self.main_frame.grid_rowconfigure(1, weight=1)

        drop_text = (
            "Drag & Drop CSV / XLSX Files Here"
            if self.TkinterDnD_Loaded
            else "Add files with + Add Files or Add Folder below"
        )
        # Drop Zone (compact — leave room for file list + state groups)
        self.drop_label = ctk.CTkLabel(
            self.main_frame,
            text=drop_text,
            height=56,
            fg_color=("gray85", "gray18"),
            text_color=("gray30", "gray70"),
            font=ctk.CTkFont(size=14, weight="bold"),
            corner_radius=10,
        )
        self.drop_label.grid(row=0, column=0, columnspan=2, padx=20, pady=(0, 8), sticky="ew")
        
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
            pass  # DnD unavailable — use Add Files / Add Folder

        # File List Scrollable Frame
        self.scrollable_frame = ctk.CTkScrollableFrame(self.main_frame, label_text="Selected Files")
        self.scrollable_frame.grid(row=1, column=0, padx=(20, 10), pady=(0, 20), sticky="nsew")
        self.scrollable_frame.grid_columnconfigure(0, weight=1)
        self.file_entry_widgets = []

        # --- Split-by-column panel ---
        self.states_outer = ctk.CTkFrame(self.main_frame, fg_color=("gray90", "gray20"), corner_radius=12)
        self.states_outer.grid(row=1, column=1, padx=(10, 20), pady=(0, 20), sticky="nsew")
        self.states_outer.grid_columnconfigure(0, weight=1)

        self.states_title = ctk.CTkLabel(
            self.states_outer, text="Split by column",
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        self.states_title.grid(row=0, column=0, padx=12, pady=(10, 2), sticky="w")

        self.column_row = ctk.CTkFrame(self.states_outer, fg_color="transparent")
        self.column_row.grid(row=1, column=0, padx=12, pady=(0, 6), sticky="ew")
        self.column_row.grid_columnconfigure(1, weight=1)

        self.column_label = ctk.CTkLabel(
            self.column_row, text="Group by:",
            font=ctk.CTkFont(size=12),
        )
        self.column_label.grid(row=0, column=0, padx=(0, 8), sticky="w")

        self.column_menu = ctk.CTkOptionMenu(
            self.column_row,
            values=[self._column_menu_placeholder],
            dynamic_resizing=False,
            height=28,
        )
        self.column_menu.grid(row=0, column=1, sticky="ew")

        self.btn_scan_states = ctk.CTkButton(
            self.states_outer, text="Scan",
            height=30, font=ctk.CTkFont(weight="bold"),
            fg_color=COLOR_SAPPHIRE, hover_color=COLOR_SAPPHIRE_HOVER,
            command=self.scan_states_event,
        )
        self.btn_scan_states.grid(row=2, column=0, padx=12, pady=(0, 6), sticky="ew")

        self.btn_save_all = ctk.CTkButton(
            self.states_outer,
            text="Save All",
            height=30,
            font=ctk.CTkFont(weight="bold"),
            fg_color=COLOR_SAPPHIRE,
            hover_color=COLOR_SAPPHIRE_HOVER,
            command=self.save_all_groups_event,
            state="disabled",
        )
        self.btn_save_all.grid(row=3, column=0, padx=12, pady=(0, 6), sticky="ew")

        self.states_scroll = ctk.CTkScrollableFrame(self.states_outer)
        self.states_scroll.grid(row=4, column=0, padx=8, pady=(0, 10), sticky="nsew")
        self.states_outer.grid_rowconfigure(4, weight=1)
        self.invalidate_state_scan()

        # --- Footer Actions ---
        self.footer_frame = ctk.CTkFrame(self, height=88, corner_radius=15)
        self.footer_frame.grid(row=1, column=1, padx=20, pady=(0, 8), sticky="ew")
        self.footer_frame.grid_columnconfigure(0, weight=1)

        # Progress bar
        self.progress_bar = ctk.CTkProgressBar(self.footer_frame, height=8, corner_radius=4)
        self.progress_bar.grid(row=0, column=0, columnspan=10, padx=20, pady=(15, 5), sticky="ew")
        self.progress_bar.set(0)

        self.btn_add = ctk.CTkButton(self.footer_frame, text="+ Add Files", height=38, font=ctk.CTkFont(weight="bold"), 
                                     command=self.add_files_event)
        self.btn_add.grid(row=1, column=1, padx=5, pady=(5, 15))

        self.btn_add_folder = ctk.CTkButton(self.footer_frame, text="📂 Add Folder", height=38, font=ctk.CTkFont(weight="bold"),
                                            command=self.add_folder_event)
        self.btn_add_folder.grid(row=1, column=2, padx=5, pady=(5, 15))

        self.btn_clear = ctk.CTkButton(self.footer_frame, text="Clear List", height=38, font=ctk.CTkFont(weight="bold"),
                                       fg_color=COLOR_RED, hover_color=COLOR_RED_HOVER, text_color="white", command=self.clear_list_event)
        self.btn_clear.grid(row=1, column=3, padx=5, pady=(5, 15))

        self.btn_merge = ctk.CTkButton(self.footer_frame, text="Merge & Export", height=38, font=ctk.CTkFont(weight="bold"),
                                       fg_color=COLOR_SAPPHIRE, hover_color=COLOR_SAPPHIRE_HOVER, command=self.merge_event)
        self.btn_merge.grid(row=1, column=4, padx=5, pady=(5, 15))

        # --- Log Console ---
        self.textbox = ctk.CTkTextbox(self, height=88)
        self.textbox.grid(row=2, column=1, padx=20, pady=(0, 12), sticky="ew")
        self.log("System Ready. Add files to begin.")
        if not self.TkinterDnD_Loaded:
            self.log(
                "Drag-and-drop unavailable — install tkinterdnd2 or use + Add Files / Add Folder."
            )

    def log(self, message):
        self.textbox.insert("end", f"> {message}\n")
        self.textbox.see("end")

    def on_drop(self, event):
        self.is_dragging = False
        self.drop_label.configure(fg_color=("gray85", "gray18"), text_color=("gray30", "gray70"))
        if event.data:
            files = self.parse_drop_files(event.data)
            self.process_added_files(files)

    def on_drag_enter(self, event):
        # Clean sapphire hover effect
        self.drop_label.configure(fg_color=("#dfe9f5", "#243a55"), text_color=COLOR_SAPPHIRE)
        return event.action

    def on_drag_leave(self, event):
        self.drop_label.configure(fg_color=("gray85", "gray18"), text_color=("gray30", "gray70"))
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
            if os.path.isdir(path):
                self.last_added_folder = os.path.abspath(path)
                self.log(f"Scanning folder: {os.path.basename(path)}...")
                added_count = 0
                for root, dirs, files in os.walk(path):
                    for file in files:
                        if file.lower().endswith(('.csv', '.xlsx', '.xls')):
                            self.add_file_to_state(os.path.join(root, file))
                            added_count += 1
                self.log(f"Found {added_count} files in folder.")
            elif path.lower().endswith(('.csv', '.xlsx', '.xls')):
                self.add_file_to_state(path)
            else:
                self.log(f"Skipped non-supported file: {os.path.basename(path)}")
        self.refresh_file_list_ui()
        self.refresh_column_dropdown()
        self.invalidate_state_scan()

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

    def read_dataframe(self, path: str) -> pd.DataFrame:
        ext = path.lower().split(".")[-1]
        if ext == "csv":
            return read_csv_flexible(path)
        return pd.read_excel(path)

    def refresh_column_dropdown(self):
        paths = [f["path"] for f in self.files_list]
        if not paths:
            self.available_columns = []
            self.column_menu.configure(values=[self._column_menu_placeholder])
            self.column_menu.set(self._column_menu_placeholder)
            return

        cols = collect_column_headers(paths)
        self.available_columns = cols
        if not cols:
            self.column_menu.configure(values=[self._column_menu_placeholder])
            self.column_menu.set(self._column_menu_placeholder)
            return

        self.column_menu.configure(values=cols)
        current = self.column_menu.get()
        if current not in cols:
            preferred = None
            for c in cols:
                if c.strip().lower() == "state":
                    preferred = c
                    break
            self.column_menu.set(preferred or cols[0])
        self.log(f"Columns available ({len(cols)}): {', '.join(cols[:8])}" + (" …" if len(cols) > 8 else ""))

    def get_selected_group_column(self) -> Optional[str]:
        sel = self.column_menu.get()
        if not sel or sel == self._column_menu_placeholder:
            return None
        return sel

    def derive_business_niche(self) -> str:
        if self.last_added_folder:
            name = os.path.basename(self.last_added_folder.rstrip(os.sep))
            return sanitize_filename_part(name)

        if not self.files_list:
            return "Export"

        parents = [os.path.basename(os.path.dirname(f["path"])) for f in self.files_list]
        parent_counts = Counter(parents)
        if len(parent_counts) == 1:
            return sanitize_filename_part(parents[0])

        niche = parent_counts.most_common(1)[0][0]
        self.log(
            f"Note: files from {len(parent_counts)} folders; using niche '{niche}' for filenames."
        )
        return sanitize_filename_part(niche)

    def _set_save_all_enabled(self, enabled: bool):
        self.btn_save_all.configure(state="normal" if enabled else "disabled")

    def _build_group_dataframe(
        self, group_key: str, group_col: str, progress_base: float = 0.0, progress_span: float = 0.0,
    ):
        """Load and combine rows matching group_key. Returns (DataFrame or None, skipped_read list)."""
        combined = []
        skipped_read: List[str] = []
        total_files = len(self.files_list)

        for i, file_obj in enumerate(self.files_list):
            path = file_obj["path"]
            try:
                df = self.read_dataframe(path)
            except Exception as ex:
                skipped_read.append(os.path.basename(path))
                if progress_span:
                    self.progress_bar.set(progress_base + progress_span * (i + 1) / total_files)
                    self.update_idletasks()
                continue
            col = resolve_column_name(list(df.columns), group_col)
            if not col:
                if progress_span:
                    self.progress_bar.set(progress_base + progress_span * (i + 1) / total_files)
                    self.update_idletasks()
                continue
            mask = df.apply(
                lambda row, gk=group_key, cn=group_col: row_matches_group_key(row, gk, cn),
                axis=1,
            )
            part = df.loc[mask].copy()
            if len(part) == 0:
                if progress_span:
                    self.progress_bar.set(progress_base + progress_span * (i + 1) / total_files)
                    self.update_idletasks()
                continue
            part["Source_File"] = os.path.basename(path)
            combined.append(part)
            if progress_span:
                self.progress_bar.set(progress_base + progress_span * (i + 1) / total_files)
                self.update_idletasks()

        if not combined:
            return None, skipped_read

        final_df = pd.concat(combined, ignore_index=True, sort=False)
        if self.dup_row_var.get():
            final_df = final_df.drop_duplicates(
                subset=[c for c in final_df.columns if c != "Source_File"]
            )
        return final_df, skipped_read

    def invalidate_state_scan(self):
        self.state_counts = Counter()
        self._set_save_all_enabled(False)
        for w in self.states_scroll.winfo_children():
            w.destroy()
        hint = ctk.CTkLabel(
            self.states_scroll,
            text='Add files, choose a column (e.g. State),\nthen Scan. Use Save All or tap one group.',
            text_color=("gray40", "gray65"),
            wraplength=220,
            justify="left",
        )
        hint.grid(row=0, column=0, padx=8, pady=8, sticky="w")

    def refresh_states_panel(self):
        for w in self.states_scroll.winfo_children():
            w.destroy()
        self.state_button_widgets.clear()
        if not self.state_counts:
            self._set_save_all_enabled(False)
            lbl = ctk.CTkLabel(
                self.states_scroll,
                text="No groups counted.\nChoose a column and click Scan again.",
                text_color=("gray40", "gray65"),
                wraplength=220,
                justify="left",
            )
            lbl.grid(row=0, column=0, padx=8, pady=8, sticky="w")
            return
        self._set_save_all_enabled(True)
        entries = sorted(
            [(name, self.state_counts[name]) for name in self.state_counts.keys()],
            key=lambda x: (x[0] != "Unknown", x[0]),
        )
        for i, (state_name, cnt) in enumerate(entries):
            label = f"{state_name}  ({cnt})"
            btn = ctk.CTkButton(
                self.states_scroll,
                text=label,
                height=30,
                anchor="w",
                font=ctk.CTkFont(size=12),
                fg_color=("gray82", "#343434"),
                hover_color=COLOR_SAPPHIRE_HOVER,
                text_color=("#1a1a1a", "#f5f5f5"),
                text_color_disabled=("gray50", "gray55"),
                command=lambda sn=state_name: self.export_state_merge(sn),
            )
            btn.grid(row=i, column=0, padx=4, pady=2, sticky="ew")
            self.states_scroll.grid_columnconfigure(0, weight=1)
            self.state_button_widgets.append(btn)

    def scan_states_event(self):
        if not self.files_list:
            messagebox.showwarning("No files", "Add CSV or Excel files first.")
            return
        group_col = self.get_selected_group_column()
        if not group_col:
            messagebox.showwarning(
                "No column",
                "Add files first, then choose a column to group by.",
            )
            return

        self.log(f'Scanning by column "{group_col}"...')
        self.progress_bar.set(0.05)
        self.update_idletasks()
        counts: Counter = Counter()
        total_files = len(self.files_list)
        skipped_no_col: List[str] = []
        try:
            for i, file_obj in enumerate(self.files_list):
                path = file_obj["path"]
                self.log(f"Scanning ({i + 1}/{total_files}): {os.path.basename(path)}...")
                try:
                    df = self.read_dataframe(path)
                except Exception as e:
                    self.log(f"Skip (read error): {os.path.basename(path)} — {e}")
                    continue
                col = resolve_column_name(list(df.columns), group_col)
                if not col:
                    skipped_no_col.append(os.path.basename(path))
                    continue
                for _, row in df.iterrows():
                    counts[group_key_from_row(row, group_col)] += 1
                self.progress_bar.set(0.05 + 0.85 * (i + 1) / total_files)
                self.update_idletasks()
            self.state_counts = counts
            self.refresh_states_panel()
            self.progress_bar.set(1.0)
            self.log(
                f"Scan complete: {sum(counts.values())} rows in "
                f"{len(counts)} group(s) (column: {group_col})."
            )
            if skipped_no_col:
                self.log(
                    f'Column "{group_col}" missing in: '
                    + ", ".join(skipped_no_col[:5])
                    + (" …" if len(skipped_no_col) > 5 else "")
                )
            if not counts:
                messagebox.showwarning(
                    "No data",
                    f'Could not read rows for column "{group_col}" in any file.',
                )
            else:
                messagebox.showinfo(
                    "Scan complete",
                    f"Found {len(counts)} group(s). Use Save All or tap one to export.",
                )
            self.after(1500, lambda: self.progress_bar.set(0))
        except Exception as e:
            self.progress_bar.set(0)
            self.log(f"❌ Scan error: {e}")
            messagebox.showerror("Scan failed", str(e))

    def export_state_merge(self, state_name: str):
        if not self.files_list:
            return
        safe = sanitize_filename_part(state_name)
        default_name = f"merged_{safe}.xlsx"
        save_path = filedialog.asksaveasfilename(
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx"), ("CSV (Comma delimited)", "*.csv")],
        )
        if not save_path:
            return
        group_col = self.get_selected_group_column()
        if not group_col:
            messagebox.showwarning("No column", "Choose a column to group by, then Scan.")
            return

        self.log(f'Exporting "{state_name}" (column: {group_col}) → {os.path.basename(save_path)}...')
        self.progress_bar.set(0.1)
        self.update_idletasks()

        try:
            final_df, skipped_read = self._build_group_dataframe(
                state_name, group_col, progress_base=0.1, progress_span=0.75,
            )
            if final_df is None or len(final_df) == 0:
                self.progress_bar.set(0)
                total_files = len(self.files_list)
                if skipped_read and total_files == len(skipped_read):
                    messagebox.showerror(
                        "Could not read files",
                        "No CSV/Excel file could be loaded. Check the log for details.",
                    )
                elif skipped_read:
                    messagebox.showwarning(
                        "No matching rows",
                        f'No rows matched "{state_name}". '
                        f"{len(skipped_read)} file(s) skipped (see log).",
                    )
                else:
                    messagebox.showinfo("No rows", f'No rows matched "{state_name}".')
                self.log("No matching rows for export.")
                return
            self.progress_bar.set(0.92)
            self.update_idletasks()
            if save_path.lower().endswith(".xlsx"):
                final_df.to_excel(save_path, index=False)
            else:
                final_df.to_csv(save_path, index=False)
            self.progress_bar.set(1.0)
            self.log(f"✅ Exported {len(final_df)} rows for {state_name}.")
            note = ""
            if skipped_read:
                note = (
                    f"\n\nNote: {len(skipped_read)} file(s) could not be read and were skipped "
                    f"(see log). Export used the remaining files only."
                )
            messagebox.showinfo(
                "Success",
                f'Exported {len(final_df)} rows for "{state_name}".\n\n{save_path}{note}',
            )
            self.after(2000, lambda: self.progress_bar.set(0))
        except Exception as e:
            self.progress_bar.set(0)
            self.log(f"❌ Export error: {e}")
            messagebox.showerror("Export failed", str(e))

    def save_all_groups_event(self):
        if not self.files_list:
            messagebox.showwarning("No files", "Add CSV or Excel files first.")
            return
        if not self.state_counts:
            messagebox.showwarning("No scan", "Scan first to list state groups.")
            return
        group_col = self.get_selected_group_column()
        if not group_col:
            messagebox.showwarning("No column", "Choose a column to group by, then Scan.")
            return

        out_dir = filedialog.askdirectory(title="Choose folder for all state files")
        if not out_dir:
            return

        niche = self.derive_business_niche()
        groups = sorted(
            self.state_counts.keys(),
            key=lambda x: (x != "Unknown", x),
        )
        self.log(f'Save All — niche "{niche}", {len(groups)} file(s) → {out_dir}')
        self.progress_bar.set(0.05)
        self.update_idletasks()

        saved = 0
        skipped_groups = 0
        try:
            for idx, group_name in enumerate(groups):
                if self.state_counts[group_name] <= 0:
                    skipped_groups += 1
                    continue
                group_progress = 0.05 + 0.9 * (idx / max(len(groups), 1))
                self.log(f'  ({idx + 1}/{len(groups)}) {group_name}...')
                final_df, _ = self._build_group_dataframe(
                    group_name,
                    group_col,
                    progress_base=group_progress,
                    progress_span=0.9 / max(len(groups), 1),
                )
                if final_df is None or len(final_df) == 0:
                    skipped_groups += 1
                    self.log(f"  Skipped (no rows): {group_name}")
                    continue
                safe_state = sanitize_filename_part(group_name)
                filename = f"{niche}_{safe_state}.xlsx"
                save_path = os.path.join(out_dir, filename)
                final_df.to_excel(save_path, index=False)
                saved += 1
                self.log(f"  ✅ {filename} ({len(final_df)} rows)")
                self.progress_bar.set(0.05 + 0.9 * (idx + 1) / len(groups))
                self.update_idletasks()

            self.progress_bar.set(1.0)
            messagebox.showinfo(
                "Save All complete",
                f"Saved {saved} file(s) to:\n{out_dir}\n\n"
                f'Naming: {niche}_StateName.xlsx',
            )
            self.log(f"Save All done: {saved} saved, {skipped_groups} skipped.")
            self.after(2000, lambda: self.progress_bar.set(0))
        except Exception as e:
            self.progress_bar.set(0)
            self.log(f"❌ Save All error: {e}")
            messagebox.showerror("Save All failed", str(e))

    def refresh_file_list_ui(self):
        for widget in self.file_entry_widgets:
            widget.destroy()
        self.file_entry_widgets = []

        for i, file_obj in enumerate(self.files_list):
            path = file_obj['path']
            name = os.path.basename(path)
            ext = path.lower().split('.')[-1]
            icon = "📊" if ext in ['xlsx', 'xls'] else "📄"
            display_name = f"{i+1}. {icon} {name}"
            status = file_obj['status']
            
            row_frame = ctk.CTkFrame(self.scrollable_frame, fg_color=("gray92", "gray22"), corner_radius=8)
            row_frame.grid(row=i, column=0, padx=8, pady=4, sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            lbl_name = ctk.CTkLabel(row_frame, text=display_name, anchor="w", font=ctk.CTkFont(size=13))
            lbl_name.grid(row=0, column=0, padx=15, pady=8, sticky="w")

            lbl_status = ctk.CTkLabel(row_frame, text=status, font=ctk.CTkFont(size=11), 
                                      text_color="orange" if "Duplicate" in status else "#4BB543")
            lbl_status.grid(row=0, column=1, padx=15)

            btn_del = ctk.CTkButton(row_frame, text="✖", width=30, height=28, fg_color="transparent", 
                                    text_color=("gray40", "gray70"), hover_color=COLOR_RED, 
                                    command=lambda p=path: self.remove_file(p))
            btn_del.grid(row=0, column=2, padx=10)
            
            # Hover effects for row
            row_frame.bind("<Enter>", lambda e, f=row_frame: f.configure(fg_color=("gray88", "gray28")))
            row_frame.bind("<Leave>", lambda e, f=row_frame: f.configure(fg_color=("gray92", "gray22")))
            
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
        self.refresh_column_dropdown()
        self.invalidate_state_scan()

    def add_files_event(self):
        paths = filedialog.askopenfilenames(filetypes=[("Data files", "*.csv *.xlsx *.xls")])
        if paths:
            self.process_added_files(paths)

    def add_folder_event(self):
        folder = filedialog.askdirectory()
        if folder:
            self.process_added_files([folder])

    def clear_list_event(self):
        self.files_list = []
        self.file_hashes = {}
        self.last_added_folder = None
        self.refresh_file_list_ui()
        self.refresh_column_dropdown()
        self.invalidate_state_scan()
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
        self.progress_bar.set(0.1)
        self.update_idletasks()
        
        try:
            combined_data = []
            skipped_read: List[str] = []
            total_files = len(self.files_list)
            for i, file_obj in enumerate(self.files_list):
                path = file_obj['path']
                self.log(f"Processing ({i+1}/{total_files}): {os.path.basename(path)}...")
                try:
                    df = self.read_dataframe(path)
                except Exception as ex:
                    skipped_read.append(os.path.basename(path))
                    self.log(f"Skipped (read error): {os.path.basename(path)} — {ex}")
                    self.progress_bar.set(0.1 + (0.7 * (i + 1) / total_files))
                    self.update_idletasks()
                    continue

                df['Source_File'] = os.path.basename(path)
                combined_data.append(df)

                self.progress_bar.set(0.1 + (0.7 * (i + 1) / total_files))
                self.update_idletasks()

            if not combined_data:
                self.progress_bar.set(0)
                messagebox.showerror(
                    "Merge Failed",
                    "No files could be read. Check the log for details.",
                )
                return

            final_df = pd.concat(combined_data, ignore_index=True, sort=False)

            if self.dup_row_var.get():
                orig_len = len(final_df)
                final_df = final_df.drop_duplicates(subset=[c for c in final_df.columns if c != 'Source_File'])
                removed = orig_len - len(final_df)
                self.log(f"Removed {removed} duplicate rows.")

            self.progress_bar.set(0.9)
            self.update_idletasks()

            if save_path.lower().endswith('.xlsx'):
                final_df.to_excel(save_path, index=False)
            else:
                final_df.to_csv(save_path, index=False)

            self.progress_bar.set(1.0)
            self.log("✅ Merge successful!")
            note = ""
            if skipped_read:
                note = (
                    f"\n\nNote: {len(skipped_read)} file(s) could not be read and were skipped "
                    f"(see log)."
                )
            messagebox.showinfo(
                "Success",
                f"Merged {len(final_df)} rows from {len(combined_data)} file(s).\n\n"
                f"Location: {save_path}{note}",
            )
            
            # Reset progress after a delay
            self.after(2000, lambda: self.progress_bar.set(0))

        except Exception as e:
            self.progress_bar.set(0)
            self.log(f"❌ Error: {str(e)}")
            messagebox.showerror("Merge Failed", f"An error occurred during merging:\n{str(e)}")

if __name__ == "__main__":
    app = App()
    app.mainloop()
