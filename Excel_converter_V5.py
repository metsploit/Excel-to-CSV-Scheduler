import os
import sys
import re
import json
import uuid
import time
import threading
import urllib.parse
from datetime import datetime
import tkinter.messagebox as messagebox
import tkinter.filedialog as filedialog
import pythoncom
import win32com.client as win32
import customtkinter as ctk

# -------------------------------------------------------------------------
# PATHS & CONSTANTS
# -------------------------------------------------------------------------

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))

TASKS_FILE = os.path.join(APP_DIR, "converter_tasks.json")
LOG_FILE = os.path.join(APP_DIR, "converter_activity.log")
LOCK_FILE = os.path.join(APP_DIR, ".excel_com.lock")

SUPPORTED_EXTS = (".xlsx", ".xlsm", ".xls", ".xlsb", ".csv")
FORMAT_MAP = {".xlsx": 51, ".xlsm": 52, ".csv": 6}
STEP_ORDER = [".xlsx", ".xlsm", ".csv"]
WIN_TASK_PREFIX = "DataConverterPro_"

RETENTION_DESCRIPTIONS = {
    "final_only": "Deletes the original file and any middle steps. Only the final output file stays.",
    "keep_converted": "Deletes the original file, but keeps every converted step (e.g. both .xlsm and .csv).",
    "keep_all": "Keeps everything — original file plus every converted file.",
}


# -------------------------------------------------------------------------
# PERSISTENT LOGGING & SAFE JSON STORAGE
# -------------------------------------------------------------------------

def write_log(message):
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{stamp}] {message}\n"
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line)
    except Exception:
        pass


def load_tasks_from_disk():
    if not os.path.exists(TASKS_FILE):
        return []
    try:
        with open(TASKS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, list) else []
    except Exception:
        return []


def save_tasks_to_disk(tasks):
    tmp = TASKS_FILE + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(tasks, f, indent=2)
        os.replace(tmp, TASKS_FILE)
    except Exception as e:
        write_log(f"Failed to save tasks file: {e}")


def update_task_status_on_disk(task_id, status_text):
    """Safely updates only last_status so background runs never overwrite UI edits."""
    tasks = load_tasks_from_disk()
    for t in tasks:
        if t.get("id") == task_id:
            t["last_status"] = status_text
            break
    save_tasks_to_disk(tasks)


# -------------------------------------------------------------------------
# CROSS-PROCESS FILE LOCK (SAFE FOR BACKGROUND + GUI TOGETHER)
# -------------------------------------------------------------------------

class CrossProcessLock:
    def __init__(self, path, timeout=300, stale_after=1800):
        self.path = path
        self.timeout = timeout
        self.stale_after = stale_after
        self.fd = None

    def __enter__(self):
        start = time.time()
        while True:
            try:
                self.fd = os.open(self.path, os.O_CREAT | os.O_EXCL | os.O_RDWR)
                os.write(self.fd, str(os.getpid()).encode("utf-8"))
                return self
            except FileExistsError:
                # Clear abandoned lock if older than stale_after seconds
                try:
                    if time.time() - os.path.getmtime(self.path) > self.stale_after:
                        os.remove(self.path)
                        continue
                except Exception:
                    pass
                if time.time() - start > self.timeout:
                    raise TimeoutError("Timed out waiting for another Excel conversion to finish.")
                time.sleep(1)

    def __exit__(self, exc_type, exc_val, exc_tb):
        try:
            if self.fd is not None:
                os.close(self.fd)
        except Exception:
            pass
        try:
            if os.path.exists(self.path):
                os.remove(self.path)
        except Exception:
            pass


# -------------------------------------------------------------------------
# WINDOWS TASK SCHEDULER INTEGRATION (RUNS EVEN WHEN APP IS CLOSED)
# -------------------------------------------------------------------------

def get_background_exec_command(task_id):
    """Returns (executable_path, arguments) that runs silently with no console window."""
    if getattr(sys, "frozen", False):
        return sys.executable, f'--run-task "{task_id}"'

    exe_dir = os.path.dirname(sys.executable)
    pythonw = os.path.join(exe_dir, "pythonw.exe")
    launcher = pythonw if os.path.exists(pythonw) else sys.executable
    script_path = os.path.abspath(__file__)
    return launcher, f'"{script_path}" --run-task "{task_id}"'


def sync_windows_task(task):
    """Creates or updates a native Windows Task Scheduler entry for this task."""
    pythoncom.CoInitialize()
    try:
        scheduler = win32.Dispatch("Schedule.Service")
        scheduler.Connect()
        root_folder = scheduler.GetFolder("\\")

        task_def = scheduler.NewTask(0)
        task_def.RegistrationInfo.Description = (
            f"Data Converter Pro — {task['name']} ({task['folder']})"
        )
        task_def.RegistrationInfo.Author = "Data Converter Pro"

        today = datetime.now().strftime("%Y-%m-%d")

        if task["mode"] == "Daily Times":
            for hhmm in task.get("times", []):
                trigger = task_def.Triggers.Create(2)  # TASK_TRIGGER_DAILY
                trigger.DaysInterval = 1
                trigger.StartBoundary = f"{today}T{hhmm}:00"
                trigger.Enabled = True
        else:
            mins = max(1, int(task.get("interval_minutes", 60)))
            trigger = task_def.Triggers.Create(2)  # TASK_TRIGGER_DAILY
            trigger.DaysInterval = 1
            trigger.StartBoundary = f"{today}T00:00:00"
            trigger.Repetition.Interval = f"PT{mins}M"
            trigger.Repetition.Duration = "P1D"
            trigger.Enabled = True

        action = task_def.Actions.Create(0)  # TASK_ACTION_EXEC
        exe_path, args = get_background_exec_command(task["id"])
        action.Path = exe_path
        action.Arguments = args
        action.WorkingDirectory = APP_DIR

        settings = task_def.Settings
        settings.Enabled = bool(task.get("enabled", True))
        settings.DisallowStartIfOnBatteries = False
        settings.StopIfGoingOnBatteries = False
        settings.StartWhenAvailable = False
        settings.MultipleInstances = 1  # Queue if another run is active
        settings.Hidden = True

        # TASK_CREATE_OR_UPDATE = 6, TASK_LOGON_INTERACTIVE_TOKEN = 3 (no admin required)
        win_name = WIN_TASK_PREFIX + task["id"]
        root_folder.RegisterTaskDefinition(win_name, task_def, 6, "", "", 3)
        return True, "Synced with Windows Scheduler"
    except Exception as e:
        write_log(f"Windows Scheduler sync error for '{task['name']}': {e}")
        return False, str(e)
    finally:
        pythoncom.CoUninitialize()


def delete_windows_task(task_id):
    pythoncom.CoInitialize()
    try:
        scheduler = win32.Dispatch("Schedule.Service")
        scheduler.Connect()
        root_folder = scheduler.GetFolder("\\")
        root_folder.DeleteTask(WIN_TASK_PREFIX + task_id, 0)
    except Exception:
        pass
    finally:
        pythoncom.CoUninitialize()


def check_windows_scheduler_available():
    pythoncom.CoInitialize()
    try:
        scheduler = win32.Dispatch("Schedule.Service")
        scheduler.Connect()
        return True
    except Exception:
        return False
    finally:
        pythoncom.CoUninitialize()


# -------------------------------------------------------------------------
# CORE EXCEL COM PIPELINE ENGINE
# -------------------------------------------------------------------------

def col_letter_to_index(letter):
    index = 0
    for char in letter.upper():
        if "A" <= char <= "Z":
            index = index * 26 + (ord(char) - ord("A")) + 1
    return index


def sanitize_sheet_name(name):
    return re.sub(r'[\\/?*\[\]:]', '-', name)[:31]


def process_columns(ws, delete_str, keep_str):
    if not delete_str and not keep_str:
        return

    max_col = ws.UsedRange.Columns.Count + ws.UsedRange.Column - 1
    if keep_str:
        keep_letters = [c.strip().upper() for c in keep_str.split(",") if c.strip()]
        keep_indices = {col_letter_to_index(c) for c in keep_letters if col_letter_to_index(c) > 0}
        for i in range(max_col, 0, -1):
            if i not in keep_indices:
                ws.Columns(i).Delete()
    elif delete_str:
        delete_letters = [c.strip().upper() for c in delete_str.split(",") if c.strip()]
        delete_indices = sorted(
            {col_letter_to_index(c) for c in delete_letters if col_letter_to_index(c) > 0},
            reverse=True,
        )
        for i in delete_indices:
            if i <= max_col:
                ws.Columns(i).Delete()


def prepare_workbook_for_csv(wb):
    try:
        max_cells = -1
        target_sheet = None
        for ws in wb.Worksheets:
            try:
                safe_name = sanitize_sheet_name(ws.Name)
                if ws.Name != safe_name:
                    ws.Name = safe_name
            except Exception:
                pass
            if ws.Visible == -1:
                total = ws.UsedRange.Rows.Count * ws.UsedRange.Columns.Count
                if total > max_cells:
                    max_cells = total
                    target_sheet = ws
        if target_sheet:
            target_sheet.Activate()
    except Exception:
        try:
            wb.Worksheets(1).Activate()
        except Exception:
            pass


def save_step(excel, src_file, target_ext, delete_cols, keep_cols):
    """Converts src_file -> base + target_ext without deleting src_file."""
    src_file = os.path.normpath(urllib.parse.unquote(src_file))
    base, ext = os.path.splitext(src_file)
    new_file = os.path.normpath(base + target_ext)

    if ext.lower() == target_ext.lower():
        return "same", src_file, "Already in format"

    try:
        wb = excel.Workbooks.Open(
            src_file, UpdateLinks=0, ReadOnly=False, Password="''", CorruptLoad=1
        )
    except Exception as e:
        return "error", None, f"Could not open ({e})"

    if delete_cols or keep_cols:
        for ws in wb.Worksheets:
            if ws.Visible == -1:
                try:
                    process_columns(ws, delete_cols, keep_cols)
                except Exception:
                    pass

    if target_ext == ".csv":
        prepare_workbook_for_csv(wb)

    if os.path.exists(new_file):
        try:
            os.remove(new_file)
        except Exception as e:
            try:
                wb.Close(False)
            except Exception:
                pass
            return "error", None, f"Cannot overwrite {os.path.basename(new_file)} ({e})"

    try:
        time.sleep(0.35)
        wb.SaveAs(new_file, FileFormat=FORMAT_MAP[target_ext])
    except Exception as e:
        try:
            wb.Close(False)
        except Exception:
            pass
        return "error", None, f"SaveAs failed ({e})"

    try:
        wb.Close(False)
        del wb
    except Exception:
        pass

    time.sleep(0.45)
    return "converted", new_file, "OK"


def collect_folder_files(folder_path, include_subfolders=True):
    found = []
    if not os.path.isdir(folder_path):
        return found
    if include_subfolders:
        for root_dir, _, files in os.walk(folder_path):
            for f in files:
                if not f.startswith("~$") and f.lower().endswith(SUPPORTED_EXTS):
                    found.append(os.path.join(root_dir, f))
    else:
        for f in os.listdir(folder_path):
            full = os.path.join(folder_path, f)
            if os.path.isfile(full) and not f.startswith("~$") and f.lower().endswith(SUPPORTED_EXTS):
                found.append(full)
    return found


def format_steps_arrow(steps):
    return "  →  ".join(["Excel"] + steps)


def execute_pipeline_batch(
    files,
    steps,
    retention_mode,
    delete_cols,
    keep_cols,
    skip_if_newer,
    on_complete=None,
    on_error=None,
):
    """
    Executes an ordered step chain (e.g. ['.xlsx', '.xlsm', '.csv']) across files.
    retention_mode: 'final_only' | 'keep_converted' | 'keep_all'
    """
    ordered_steps = [s for s in STEP_ORDER if s in steps]
    if not ordered_steps:
        if on_error:
            on_error("No output formats selected.")
        return {"converted": 0, "skipped": 0, "errors": 0}

    final_ext = ordered_steps[-1]

    try:
        with CrossProcessLock(LOCK_FILE):
            pythoncom.CoInitialize()
            excel = None
            stats = {"converted": 0, "skipped": 0, "errors": 0}
            processed_bases = set()

            try:
                excel = win32.DispatchEx("Excel.Application")
                for prop, val in [
                    ("Visible", False),
                    ("DisplayAlerts", False),
                    ("ScreenUpdating", False),
                    ("EnableEvents", False),
                    ("AutomationSecurity", 3),
                ]:
                    try:
                        setattr(excel, prop, val)
                    except Exception:
                        pass

                # Sort so raw Excel files (.xls/.xlsb/.xlsx) are processed before .xlsm/.csv
                priority = {".xls": 0, ".xlsb": 1, ".xlsx": 2, ".xlsm": 3, ".csv": 4}
                sorted_files = sorted(
                    files, key=lambda p: priority.get(os.path.splitext(p)[1].lower(), 5)
                )

                for orig_file in sorted_files:
                    orig_norm = os.path.normpath(urllib.parse.unquote(orig_file))
                    base, orig_ext = os.path.splitext(orig_norm)
                    orig_ext_l = orig_ext.lower()
                    base_key = base.lower()

                    # Skip if already processed via another source file with same base name in this run
                    if base_key in processed_bases:
                        stats["skipped"] += 1
                        continue

                    # Skip if file is already in the final target format
                    if orig_ext_l == final_ext:
                        stats["skipped"] += 1
                        continue

                    # Skip if final output already exists and is up to date (for scheduled runs)
                    final_path = os.path.normpath(base + final_ext)
                    if skip_if_newer and os.path.exists(final_path):
                        try:
                            if os.path.getmtime(final_path) >= os.path.getmtime(orig_norm):
                                stats["skipped"] += 1
                                continue
                        except Exception:
                            pass

                    # Build applicable steps starting after or including current format
                    # Example: if steps=['.xlsx', '.xlsm', '.csv'] and file is .xlsx -> run ['.xlsm', '.csv']
                    if orig_ext_l in ordered_steps:
                        idx = ordered_steps.index(orig_ext_l)
                        steps_to_run = ordered_steps[idx + 1 :]
                    else:
                        steps_to_run = list(ordered_steps)

                    if not steps_to_run:
                        stats["skipped"] += 1
                        continue

                    current_file = orig_norm
                    created_files = []
                    filters_applied = False
                    chain_failed = False

                    for target_ext in steps_to_run:
                        del_c = "" if filters_applied else delete_cols
                        keep_c = "" if filters_applied else keep_cols
                        status, out_path, msg = save_step(excel, current_file, target_ext, del_c, keep_c)

                        if status == "error":
                            write_log(f"Error [{os.path.basename(current_file)} → {target_ext}]: {msg}")
                            stats["errors"] += 1
                            chain_failed = True
                            break

                        if status == "converted":
                            filters_applied = True
                            created_files.append(out_path)
                            write_log(
                                f"Converted: {os.path.basename(current_file)} → {os.path.basename(out_path)}"
                            )
                            current_file = out_path

                    if chain_failed:
                        continue

                    processed_bases.add(base_key)
                    stats["converted"] += 1

                    # Cleanup according to retention_mode
                    if retention_mode == "final_only":
                        # Remove original and all intermediate files except the final output
                        to_remove = [orig_norm] + created_files[:-1]
                        for path in to_remove:
                            if os.path.normcase(path) != os.path.normcase(current_file):
                                try:
                                    if os.path.exists(path):
                                        os.remove(path)
                                except Exception:
                                    pass
                    elif retention_mode == "keep_converted":
                        # Remove original ONLY if it wasn't one of the requested output formats
                        if orig_ext_l not in ordered_steps:
                            try:
                                if os.path.exists(orig_norm):
                                    os.remove(orig_norm)
                            except Exception:
                                pass
                    # 'keep_all' removes nothing

            except Exception as e:
                err_msg = f"Excel engine error: {e}"
                write_log(err_msg)
                if on_error:
                    on_error(err_msg)
                return stats
            finally:
                try:
                    if excel is not None and hasattr(excel, "Quit"):
                        excel.Quit()
                except Exception:
                    pass
                pythoncom.CoUninitialize()

            if on_complete:
                on_complete(stats)
            return stats

    except TimeoutError as e:
        write_log(str(e))
        if on_error:
            on_error(str(e))
        return {"converted": 0, "skipped": 0, "errors": 1}


def run_headless_task(task_id):
    """Entry point invoked silently by Windows Task Scheduler even when GUI is closed."""
    tasks = load_tasks_from_disk()
    task = next((t for t in tasks if t.get("id") == task_id), None)
    if not task:
        write_log(f"[Background] Task ID '{task_id}' not found in converter_tasks.json.")
        return

    if not task.get("enabled", True):
        write_log(f"[Background] Task '{task['name']}' is paused — skipping.")
        return

    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    files = collect_folder_files(task["folder"], include_subfolders=task.get("include_subfolders", True))
    if not files:
        update_task_status_on_disk(task_id, f"{stamp} · No files found")
        write_log(f"[Background] '{task['name']}': no supported files in {task['folder']}")
        return

    write_log(f"[Background] Starting '{task['name']}' ({len(files)} file(s))...")
    stats = execute_pipeline_batch(
        files=files,
        steps=task.get("steps", [".xlsm"]),
        retention_mode=task.get("retention_mode", "final_only"),
        delete_cols=task.get("delete_cols", ""),
        keep_cols=task.get("keep_cols", ""),
        skip_if_newer=True,
    )
    summary = f"{stamp} · Conv: {stats['converted']}, Skip: {stats['skipped']}, Err: {stats['errors']}"
    update_task_status_on_disk(task_id, summary)
    write_log(f"[Background] Finished '{task['name']}' — {summary}")


# -------------------------------------------------------------------------
# REUSABLE VISUAL PIPELINE BUILDER COMPONENT
# -------------------------------------------------------------------------

class PipelineSelectorFrame(ctk.CTkFrame):
    """Clear visual step selector: choose .xlsx, .xlsm, .csv in sequence + retention rule."""

    def __init__(self, master, initial_steps=None, initial_retention="final_only", **kwargs):
        super().__init__(
            master,
            fg_color="#FFFFFF",
            corner_radius=12,
            border_width=1,
            border_color="#E5E5EA",
            **kwargs,
        )
        initial_steps = initial_steps or [".xlsm"]

        self.var_xlsx = ctk.BooleanVar(value=".xlsx" in initial_steps)
        self.var_xlsm = ctk.BooleanVar(value=".xlsm" in initial_steps)
        self.var_csv = ctk.BooleanVar(value=".csv" in initial_steps)
        self.retention_map = {
            "Keep Final Only": "final_only",
            "Keep All Steps": "keep_converted",
            "Keep Everything": "keep_all",
        }
        self.retention_rev = {v: k for k, v in self.retention_map.items()}
        self.retention_var = ctk.StringVar(
            value=self.retention_rev.get(initial_retention, "Keep Final Only")
        )

        # Header
        ctk.CTkLabel(
            self,
            text="Conversion Steps (pick one or chain multiple in order)",
            font=("Segoe UI", 13, "bold"),
            text_color="#1D1D1F",
        ).pack(anchor="w", padx=16, pady=(12, 8))

        # 3 Visual Step Checkboxes
        steps_row = ctk.CTkFrame(self, fg_color="transparent")
        steps_row.pack(fill="x", padx=16, pady=(0, 8))

        for idx, (label, sub, var) in enumerate(
            [
                ("Step 1: .xlsx", "Standard Excel", self.var_xlsx),
                ("Step 2: .xlsm", "Macro-Enabled", self.var_xlsm),
                ("Step 3: .csv", "Plain Data", self.var_csv),
            ]
        ):
            box = ctk.CTkFrame(
                steps_row, fg_color="#F8F9FB", corner_radius=10, border_width=1, border_color="#E5E5EA"
            )
            box.pack(side="left", fill="x", expand=True, padx=(0 if idx == 0 else 6, 0))
            ctk.CTkCheckBox(
                box,
                text=label,
                variable=var,
                font=("Segoe UI", 13, "bold"),
                text_color="#1D1D1F",
                command=self.update_preview,
            ).pack(anchor="w", padx=12, pady=(8, 0))
            ctk.CTkLabel(
                box, text=sub, font=("Segoe UI", 11), text_color="#6E6E73"
            ).pack(anchor="w", padx=38, pady=(0, 8))

        # Live Flow Preview Pill
        preview_wrap = ctk.CTkFrame(self, fg_color="#EEF5FF", corner_radius=8)
        preview_wrap.pack(fill="x", padx=16, pady=(2, 12))
        self.preview_label = ctk.CTkLabel(
            preview_wrap,
            text="",
            font=("Segoe UI", 12, "bold"),
            text_color="#0052CC",
        )
        self.preview_label.pack(anchor="w", padx=12, pady=7)

        # Retention Selector
        ctk.CTkLabel(
            self,
            text="After conversion, what files should remain in the folder?",
            font=("Segoe UI", 12, "bold"),
            text_color="#1D1D1F",
        ).pack(anchor="w", padx=16, pady=(0, 6))

        self.retention_seg = ctk.CTkSegmentedButton(
            self,
            values=list(self.retention_map.keys()),
            variable=self.retention_var,
            command=lambda _: self.update_preview(),
            height=32,
            font=("Segoe UI", 12, "bold"),
        )
        self.retention_seg.pack(fill="x", padx=16, pady=(0, 4))

        self.retention_hint = ctk.CTkLabel(
            self, text="", font=("Segoe UI", 11), text_color="#6E6E73", wraplength=540, justify="left"
        )
        self.retention_hint.pack(anchor="w", padx=16, pady=(2, 12))

        self.update_preview()

    def get_steps(self):
        steps = []
        if self.var_xlsx.get():
            steps.append(".xlsx")
        if self.var_xlsm.get():
            steps.append(".xlsm")
        if self.var_csv.get():
            steps.append(".csv")
        return steps

    def get_retention(self):
        return self.retention_map[self.retention_var.get()]

    def update_preview(self):
        steps = self.get_steps()
        if not steps:
            self.preview_label.configure(
                text="⚠ Select at least one target format above.", text_color="#C62828"
            )
        else:
            self.preview_label.configure(
                text="Flow:  " + format_steps_arrow(steps), text_color="#0052CC"
            )
        self.retention_hint.configure(text=RETENTION_DESCRIPTIONS[self.get_retention()])


# -------------------------------------------------------------------------
# CREATE / EDIT SCHEDULED TASK MODAL
# -------------------------------------------------------------------------

class TaskEditorModal(ctk.CTkToplevel):
    def __init__(self, parent, on_save, existing_task=None):
        super().__init__(parent)
        self.on_save = on_save
        self.existing_task = existing_task
        self.is_edit = existing_task is not None
        self.title("Edit Scheduled Task" if self.is_edit else "Create Scheduled Task")
        self.geometry("640x680")
        self.minsize(600, 560)
        self.configure(fg_color="#F5F5F7")
        self.transient(parent)
        self.grab_set()

        t = existing_task or {}
        self.times_list = list(t.get("times", ["09:00", "11:30", "14:00", "16:30", "19:00"]))
        self.folder_var = ctk.StringVar(value=t.get("folder", ""))
        self.mode_var = ctk.StringVar(value=t.get("mode", "Daily Times"))
        self.subfolders_var = ctk.BooleanVar(value=t.get("include_subfolders", True))

        # Scrollable body so everything fits comfortably on any screen size
        self.body = ctk.CTkScrollableFrame(self, fg_color="transparent")
        self.body.pack(fill="both", expand=True, padx=18, pady=(14, 6))

        # 1. Name & Folder Card
        basic_card = ctk.CTkFrame(
            self.body, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E5E5EA"
        )
        basic_card.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(
            basic_card, text="Task Details", font=("Segoe UI", 13, "bold"), text_color="#1D1D1F"
        ).pack(anchor="w", padx=16, pady=(12, 6))

        self.name_entry = ctk.CTkEntry(
            basic_card, placeholder_text="Task Name (e.g., Sales Folder 5x Daily)", height=36
        )
        self.name_entry.pack(fill="x", padx=16, pady=(0, 8))
        if t.get("name"):
            self.name_entry.insert(0, t["name"])

        folder_row = ctk.CTkFrame(basic_card, fg_color="transparent")
        folder_row.pack(fill="x", padx=16, pady=(0, 8))

        ctk.CTkEntry(
            folder_row, textvariable=self.folder_var, placeholder_text="Choose folder to automate...", height=36
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(folder_row, text="Browse", width=86, height=36, command=self.pick_folder).pack(side="left")

        ctk.CTkCheckBox(
            basic_card, text="Include files inside subfolders", variable=self.subfolders_var, font=("Segoe UI", 12)
        ).pack(anchor="w", padx=16, pady=(0, 12))

        # 2. Visual Pipeline Selector
        self.pipeline_widget = PipelineSelectorFrame(
            self.body,
            initial_steps=t.get("steps", [".xlsm", ".csv"]),
            initial_retention=t.get("retention_mode", "final_only"),
        )
        self.pipeline_widget.pack(fill="x", pady=(0, 12))

        # 3. Schedule Card
        sched_card = ctk.CTkFrame(
            self.body, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E5E5EA"
        )
        sched_card.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(
            sched_card, text="Schedule Timing", font=("Segoe UI", 13, "bold"), text_color="#1D1D1F"
        ).pack(anchor="w", padx=16, pady=(12, 8))

        self.mode_seg = ctk.CTkSegmentedButton(
            sched_card,
            values=["Daily Times", "Repeat Interval"],
            variable=self.mode_var,
            command=lambda _: self.render_schedule_controls(),
            height=32,
            font=("Segoe UI", 12, "bold"),
        )
        self.mode_seg.pack(fill="x", padx=16, pady=(0, 10))

        self.sched_dynamic_frame = ctk.CTkFrame(sched_card, fg_color="transparent")
        self.sched_dynamic_frame.pack(fill="x", padx=16, pady=(0, 12))

        self.interval_val = str(t.get("interval_minutes", 60))
        self.render_schedule_controls()

        # 4. Optional Column Filters Card
        col_card = ctk.CTkFrame(
            self.body, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E5E5EA"
        )
        col_card.pack(fill="x", pady=(0, 8))

        ctk.CTkLabel(
            col_card, text="Column Filtering (Optional)", font=("Segoe UI", 13, "bold"), text_color="#1D1D1F"
        ).pack(anchor="w", padx=16, pady=(12, 4))
        ctk.CTkLabel(
            col_card,
            text="Use column letters separated by commas (e.g. A, C). Leave blank to keep all columns.",
            font=("Segoe UI", 11),
            text_color="#6E6E73",
        ).pack(anchor="w", padx=16, pady=(0, 8))

        col_row = ctk.CTkFrame(col_card, fg_color="transparent")
        col_row.pack(fill="x", padx=16, pady=(0, 12))

        self.del_entry = ctk.CTkEntry(col_row, placeholder_text="Delete ONLY (e.g. A, C)", height=34)
        self.del_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        if t.get("delete_cols"):
            self.del_entry.insert(0, t["delete_cols"])
        self.del_entry.bind("<KeyRelease>", lambda e: self.clear_peer(self.del_entry, self.keep_entry))

        self.keep_entry = ctk.CTkEntry(col_row, placeholder_text="Keep ONLY (e.g. B, D)", height=34)
        self.keep_entry.pack(side="left", fill="x", expand=True, padx=(8, 0))
        if t.get("keep_cols"):
            self.keep_entry.insert(0, t["keep_cols"])
        self.keep_entry.bind("<KeyRelease>", lambda e: self.clear_peer(self.keep_entry, self.del_entry))

        # Footer Buttons
        footer = ctk.CTkFrame(self, fg_color="transparent")
        footer.pack(fill="x", padx=22, pady=(4, 14))

        ctk.CTkButton(
            footer,
            text="Cancel",
            width=100,
            height=38,
            fg_color="#E5E5EA",
            text_color="#1D1D1F",
            hover_color="#D1D1D6",
            command=self.destroy,
        ).pack(side="right", padx=(8, 0))

        ctk.CTkButton(
            footer,
            text="Save Changes" if self.is_edit else "Create & Schedule Task",
            height=38,
            font=("Segoe UI", 13, "bold"),
            command=self.save_clicked,
        ).pack(side="right")

        self.after(80, self.focus_force)

    def clear_peer(self, active, other):
        if active.get():
            other.delete(0, "end")

    def pick_folder(self):
        folder = filedialog.askdirectory(parent=self, title="Select Folder to Automate")
        if folder:
            self.folder_var.set(folder)

    def render_schedule_controls(self):
        for w in self.sched_dynamic_frame.winfo_children():
            w.destroy()

        if self.mode_var.get() == "Daily Times":
            # Picker row
            picker = ctk.CTkFrame(self.sched_dynamic_frame, fg_color="transparent")
            picker.pack(fill="x", pady=(0, 8))

            self.hour_var = ctk.StringVar(value="09")
            self.min_var = ctk.StringVar(value="00")

            ctk.CTkLabel(picker, text="Add Time (24h):", font=("Segoe UI", 12)).pack(side="left", padx=(0, 6))
            ctk.CTkOptionMenu(
                picker, values=[f"{h:02d}" for h in range(24)], variable=self.hour_var, width=68, height=30
            ).pack(side="left")
            ctk.CTkLabel(picker, text=":", font=("Segoe UI", 14, "bold")).pack(side="left", padx=4)
            ctk.CTkOptionMenu(
                picker, values=[f"{m:02d}" for m in range(0, 60, 5)], variable=self.min_var, width=68, height=30
            ).pack(side="left", padx=(0, 8))

            ctk.CTkButton(picker, text="+ Add", width=64, height=30, command=self.add_time_chip).pack(side="left")
            ctk.CTkButton(
                picker,
                text="5x / Day Preset",
                width=110,
                height=30,
                fg_color="#E5E5EA",
                text_color="#1D1D1F",
                hover_color="#D1D1D6",
                command=self.apply_5x_preset,
            ).pack(side="right")

            self.chips_container = ctk.CTkFrame(self.sched_dynamic_frame, fg_color="#F8F9FB", corner_radius=8)
            self.chips_container.pack(fill="x", pady=(2, 0))
            self.render_time_chips()
        else:
            row = ctk.CTkFrame(self.sched_dynamic_frame, fg_color="transparent")
            row.pack(fill="x", pady=4)
            ctk.CTkLabel(row, text="Run automatically every", font=("Segoe UI", 12)).pack(side="left", padx=(0, 8))
            self.interval_entry = ctk.CTkEntry(row, width=80, height=32)
            self.interval_entry.insert(0, self.interval_val)
            self.interval_entry.pack(side="left", padx=(0, 8))
            ctk.CTkLabel(row, text="minute(s) (e.g. 60 = hourly, 180 = every 3 hrs)", font=("Segoe UI", 12), text_color="#6E6E73").pack(side="left")

    def render_time_chips(self):
        for w in self.chips_container.winfo_children():
            w.destroy()

        if not self.times_list:
            ctk.CTkLabel(
                self.chips_container,
                text="No times added yet. Pick a time above and click + Add.",
                font=("Segoe UI", 11),
                text_color="#86868B",
            ).pack(pady=10)
            return

        # Wrap chips into rows of 5
        row_frame = None
        for i, t_str in enumerate(sorted(self.times_list)):
            if i % 5 == 0:
                row_frame = ctk.CTkFrame(self.chips_container, fg_color="transparent")
                row_frame.pack(fill="x", padx=8, pady=4)
            ctk.CTkButton(
                row_frame,
                text=f"{t_str}  ×",
                width=82,
                height=28,
                corner_radius=14,
                fg_color="#E1EFFF",
                text_color="#0052CC",
                hover_color="#CBE2FF",
                font=("Segoe UI", 12, "bold"),
                command=lambda ts=t_str: self.remove_time_chip(ts),
            ).pack(side="left", padx=4)

    def add_time_chip(self):
        val = f"{self.hour_var.get()}:{self.min_var.get()}"
        if val not in self.times_list:
            self.times_list.append(val)
            self.times_list.sort()
            self.render_time_chips()

    def remove_time_chip(self, ts):
        if ts in self.times_list:
            self.times_list.remove(ts)
            self.render_time_chips()

    def apply_5x_preset(self):
        self.times_list = ["09:00", "11:30", "14:00", "16:30", "19:00"]
        self.render_time_chips()

    def save_clicked(self):
        name = self.name_entry.get().strip() or "Untitled Task"
        folder = self.folder_var.get().strip()
        steps = self.pipeline_widget.get_steps()

        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("Invalid Folder", "Please select an existing folder.", parent=self)
            return
        if not steps:
            messagebox.showwarning("Select Format", "Choose at least one target format (.xlsx, .xlsm, or .csv).", parent=self)
            return

        mode = self.mode_var.get()
        interval_mins = 60
        times = []

        if mode == "Daily Times":
            if not self.times_list:
                messagebox.showwarning("No Times", "Add at least one daily run time.", parent=self)
                return
            times = sorted(set(self.times_list))
        else:
            try:
                interval_mins = int(self.interval_entry.get().strip())
                if interval_mins < 1:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Invalid Interval", "Enter a valid number of minutes (1 or more).", parent=self)
                return

        task_data = {
            "id": self.existing_task["id"] if self.is_edit else str(uuid.uuid4())[:8],
            "name": name,
            "folder": os.path.normpath(folder),
            "steps": steps,
            "retention_mode": self.pipeline_widget.get_retention(),
            "mode": mode,
            "times": times,
            "interval_minutes": interval_mins,
            "delete_cols": self.del_entry.get().strip(),
            "keep_cols": self.keep_entry.get().strip(),
            "include_subfolders": self.subfolders_var.get(),
            "enabled": self.existing_task.get("enabled", True) if self.is_edit else True,
            "last_status": self.existing_task.get("last_status", "Never run") if self.is_edit else "Never run",
        }

        self.on_save(task_data, is_edit=self.is_edit)
        self.destroy()


# -------------------------------------------------------------------------
# MAIN SIDEBAR APPLICATION
# -------------------------------------------------------------------------

class DataConverterProApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Data Converter Pro")
        self.geometry("960x690")
        self.minsize(880, 620)

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        self.configure(fg_color="#F5F5F7")

        self.win_sched_ok = check_windows_scheduler_available()
        self.tasks = load_tasks_from_disk()
        self.last_tasks_mtime = self._mtime(TASKS_FILE)
        self.last_log_mtime = self._mtime(LOG_FILE)
        self.current_page = "manual"

        self.build_layout()
        self.show_page("manual")

        # Sync existing tasks to Windows Scheduler on launch
        if self.win_sched_ok:
            for t in self.tasks:
                sync_windows_task(t)

        # Periodically refresh logs & task status if background jobs ran
        self.after(3000, self.poll_background_updates)

    def _mtime(self, path):
        try:
            return os.path.getmtime(path)
        except Exception:
            return 0.0

    # ---------------------------------------------------------------------
    # LAYOUT & NAVIGATION
    # ---------------------------------------------------------------------

    def build_layout(self):
        # Left Sidebar
        self.sidebar = ctk.CTkFrame(self, width=220, corner_radius=0, fg_color="#FFFFFF")
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        # Subtle vertical divider
        ctk.CTkFrame(self, width=1, corner_radius=0, fg_color="#E5E5EA").pack(side="left", fill="y")

        # Brand Header
        ctk.CTkLabel(
            self.sidebar,
            text="Data Converter",
            font=("Segoe UI", 20, "bold"),
            text_color="#1D1D1F",
        ).pack(anchor="w", padx=20, pady=(24, 0))
        ctk.CTkLabel(
            self.sidebar,
            text="Excel Pipeline Studio",
            font=("Segoe UI", 12),
            text_color="#86868B",
        ).pack(anchor="w", padx=20, pady=(0, 24))

        # Nav Buttons
        self.nav_buttons = {}
        nav_items = [
            ("manual", "⚡  Quick Convert"),
            ("scheduler", "🗓  Scheduled Tasks"),
            ("logs", "📋  Activity Log"),
        ]
        for key, text in nav_items:
            btn = ctk.CTkButton(
                self.sidebar,
                text=text,
                anchor="w",
                height=42,
                corner_radius=10,
                font=("Segoe UI", 13, "bold"),
                fg_color="transparent",
                text_color="#3A3A3C",
                hover_color="#F0F0F5",
                command=lambda k=key: self.show_page(k),
            )
            btn.pack(fill="x", padx=14, pady=4)
            self.nav_buttons[key] = btn

        # Bottom Background Status Card
        status_card = ctk.CTkFrame(
            self.sidebar,
            fg_color="#E8F5E9" if self.win_sched_ok else "#FFF3E0",
            corner_radius=10,
        )
        status_card.pack(side="bottom", fill="x", padx=14, pady=18)

        ctk.CTkLabel(
            status_card,
            text="● Runs While Closed" if self.win_sched_ok else "● Scheduler Limited",
            font=("Segoe UI", 12, "bold"),
            text_color="#1B5E20" if self.win_sched_ok else "#E65100",
        ).pack(anchor="w", padx=12, pady=(8, 2))

        ctk.CTkLabel(
            status_card,
            text=(
                "Tasks are registered in Windows and run even if this window is closed."
                if self.win_sched_ok
                else "Windows Task Scheduler access blocked."
            ),
            font=("Segoe UI", 11),
            text_color="#3A3A3C",
            wraplength=170,
            justify="left",
        ).pack(anchor="w", padx=12, pady=(0, 10))

        # Main Content Area
        self.content_area = ctk.CTkFrame(self, fg_color="transparent")
        self.content_area.pack(side="left", fill="both", expand=True, padx=26, pady=22)

        self.pages = {}
        self.build_manual_page()
        self.build_scheduler_page()
        self.build_logs_page()

    def show_page(self, key):
        self.current_page = key
        for k, frame in self.pages.items():
            frame.pack_forget()
        self.pages[key].pack(fill="both", expand=True)

        for k, btn in self.nav_buttons.items():
            if k == key:
                btn.configure(fg_color="#E8F0FE", text_color="#0052CC")
            else:
                btn.configure(fg_color="transparent", text_color="#3A3A3C")

        if key == "scheduler":
            self.refresh_task_cards()
        elif key == "logs":
            self.refresh_log_view()

    # ---------------------------------------------------------------------
    # PAGE 1: QUICK CONVERT (MANUAL)
    # ---------------------------------------------------------------------

    def build_manual_page(self):
        page = ctk.CTkFrame(self.content_area, fg_color="transparent")
        self.pages["manual"] = page

        ctk.CTkLabel(
            page, text="Quick Convert", font=("Segoe UI", 24, "bold"), text_color="#1D1D1F"
        ).pack(anchor="w")
        ctk.CTkLabel(
            page,
            text="Run a single conversion or a multi-step Excel pipeline right now.",
            font=("Segoe UI", 13),
            text_color="#6E6E73",
        ).pack(anchor="w", pady=(2, 16))

        self.manual_pipeline = PipelineSelectorFrame(
            page, initial_steps=[".xlsx", ".xlsm", ".csv"], initial_retention="final_only"
        )
        self.manual_pipeline.pack(fill="x", pady=(0, 14))

        # Column Filtering Card
        col_card = ctk.CTkFrame(
            page, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E5E5EA"
        )
        col_card.pack(fill="x", pady=(0, 16))

        ctk.CTkLabel(
            col_card, text="Column Filtering (Optional)", font=("Segoe UI", 13, "bold"), text_color="#1D1D1F"
        ).pack(anchor="w", padx=16, pady=(12, 4))
        ctk.CTkLabel(
            col_card,
            text="Filter by column letters (e.g., A, B, D). Leave both blank to keep all columns.",
            font=("Segoe UI", 11),
            text_color="#6E6E73",
        ).pack(anchor="w", padx=16, pady=(0, 10))

        row = ctk.CTkFrame(col_card, fg_color="transparent")
        row.pack(fill="x", padx=16, pady=(0, 14))

        self.m_del_entry = ctk.CTkEntry(row, placeholder_text="Delete ONLY (e.g., A, C)", height=36)
        self.m_del_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.m_del_entry.bind("<KeyRelease>", lambda e: self._clear_peer(self.m_del_entry, self.m_keep_entry))

        self.m_keep_entry = ctk.CTkEntry(row, placeholder_text="Keep ONLY (e.g., B, D)", height=36)
        self.m_keep_entry.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.m_keep_entry.bind("<KeyRelease>", lambda e: self._clear_peer(self.m_keep_entry, self.m_del_entry))

        # Action Buttons
        btn_row = ctk.CTkFrame(page, fg_color="transparent")
        btn_row.pack(fill="x", pady=(4, 8))

        self.btn_convert_files = ctk.CTkButton(
            btn_row,
            text="Select Files & Convert",
            height=46,
            corner_radius=10,
            font=("Segoe UI", 14, "bold"),
            command=self.manual_select_files,
        )
        self.btn_convert_files.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.btn_convert_folder = ctk.CTkButton(
            btn_row,
            text="Select Folder & Convert",
            height=46,
            corner_radius=10,
            font=("Segoe UI", 14, "bold"),
            fg_color="#E5E5EA",
            text_color="#1D1D1F",
            hover_color="#D1D1D6",
            command=self.manual_select_folder,
        )
        self.btn_convert_folder.pack(side="left", fill="x", expand=True, padx=(8, 0))

        self.manual_status = ctk.CTkLabel(page, text="", font=("Segoe UI", 13), text_color="#0052CC")
        self.manual_status.pack(anchor="w", pady=(8, 0))

    def _clear_peer(self, active, other):
        if active.get():
            other.delete(0, "end")

    def set_manual_controls(self, enabled):
        state = "normal" if enabled else "disabled"
        self.btn_convert_files.configure(state=state)
        self.btn_convert_folder.configure(state=state)

    def start_manual_run(self, files):
        steps = self.manual_pipeline.get_steps()
        if not steps:
            messagebox.showwarning("No Format Selected", "Select at least one output format first.")
            return

        retention = self.manual_pipeline.get_retention()
        if retention != "keep_all":
            msg = (
                f"Process {len(files)} file(s)?\n\n"
                f"Pipeline: {format_steps_arrow(steps)}\n"
                f"Cleanup: {RETENTION_DESCRIPTIONS[retention]}"
            )
            if not messagebox.askyesno("Confirm Conversion", msg, icon="warning"):
                return

        self.set_manual_controls(False)
        self.manual_status.configure(text=f"Processing {len(files)} file(s)...", text_color="#0052CC")
        write_log(f"[Manual] Starting {format_steps_arrow(steps)} on {len(files)} file(s).")

        def done(stats):
            summary = f"Finished · Converted: {stats['converted']} · Skipped: {stats['skipped']} · Errors: {stats['errors']}"
            write_log(f"[Manual] {summary}")

            def _ui():
                self.manual_status.configure(text=summary, text_color="#1B5E20")
                self.set_manual_controls(True)
                messagebox.showinfo("Conversion Complete", summary)

            self.after(0, _ui)

        def fail(err):
            def _ui():
                self.manual_status.configure(text="Failed — see Activity Log.", text_color="#C62828")
                self.set_manual_controls(True)
                messagebox.showerror("Error", err)

            self.after(0, _ui)

        threading.Thread(
            target=execute_pipeline_batch,
            args=(
                files,
                steps,
                retention,
                self.m_del_entry.get().strip(),
                self.m_keep_entry.get().strip(),
                False,
                done,
                fail,
            ),
            daemon=True,
        ).start()

    def manual_select_files(self):
        paths = filedialog.askopenfilenames(
            title="Select Excel or CSV Files",
            filetypes=[("Excel & CSV Files", "*.xlsx;*.xlsm;*.xls;*.xlsb;*.csv")],
        )
        if paths:
            self.start_manual_run(list(paths))

    def manual_select_folder(self):
        folder = filedialog.askdirectory(title="Select Folder to Convert")
        if folder:
            files = collect_folder_files(folder, include_subfolders=True)
            if files:
                self.start_manual_run(files)
            else:
                messagebox.showinfo("No Files Found", "No Excel or CSV files found in that folder.")

    # ---------------------------------------------------------------------
    # PAGE 2: SCHEDULED TASKS (CREATE, EDIT, TOGGLE, RUN, DELETE)
    # ---------------------------------------------------------------------

    def build_scheduler_page(self):
        page = ctk.CTkFrame(self.content_area, fg_color="transparent")
        self.pages["scheduler"] = page

        top = ctk.CTkFrame(page, fg_color="transparent")
        top.pack(fill="x", pady=(0, 14))

        left_hdr = ctk.CTkFrame(top, fg_color="transparent")
        left_hdr.pack(side="left")
        ctk.CTkLabel(
            left_hdr, text="Scheduled Tasks", font=("Segoe UI", 24, "bold"), text_color="#1D1D1F"
        ).pack(anchor="w")
        ctk.CTkLabel(
            left_hdr,
            text="Automated folder pipelines run automatically in the background — even when this app is closed.",
            font=("Segoe UI", 12),
            text_color="#6E6E73",
        ).pack(anchor="w")

        ctk.CTkButton(
            top,
            text="+ New Task",
            height=40,
            width=126,
            corner_radius=10,
            font=("Segoe UI", 13, "bold"),
            command=self.open_create_task_modal,
        ).pack(side="right", pady=4)

        self.tasks_scroll = ctk.CTkScrollableFrame(page, fg_color="transparent")
        self.tasks_scroll.pack(fill="both", expand=True)

    def open_create_task_modal(self):
        TaskEditorModal(self, on_save=self.save_task_from_modal, existing_task=None)

    def open_edit_task_modal(self, task):
        TaskEditorModal(self, on_save=self.save_task_from_modal, existing_task=task)

    def save_task_from_modal(self, task_data, is_edit):
        if is_edit:
            self.tasks = [task_data if t["id"] == task_data["id"] else t for t in self.tasks]
            write_log(f"Updated task '{task_data['name']}'.")
        else:
            self.tasks.append(task_data)
            write_log(f"Created task '{task_data['name']}'.")

        save_tasks_to_disk(self.tasks)
        self.last_tasks_mtime = self._mtime(TASKS_FILE)

        ok, msg = sync_windows_task(task_data)
        if not ok:
            messagebox.showwarning(
                "Windows Scheduler Warning",
                f"Task saved, but Windows Scheduler registration failed:\n{msg}",
            )

        self.refresh_task_cards()

    def toggle_task_enabled(self, task_id, enabled):
        for t in self.tasks:
            if t["id"] == task_id:
                t["enabled"] = bool(enabled)
                save_tasks_to_disk(self.tasks)
                self.last_tasks_mtime = self._mtime(TASKS_FILE)
                sync_windows_task(t)
                write_log(f"Task '{t['name']}' {'enabled' if enabled else 'paused'}.")
                break

    def delete_task(self, task):
        if not messagebox.askyesno(
            "Delete Task",
            f"Delete scheduled task '{task['name']}' and remove it from Windows Scheduler?",
        ):
            return
        delete_windows_task(task["id"])
        self.tasks = [t for t in self.tasks if t["id"] != task["id"]]
        save_tasks_to_disk(self.tasks)
        self.last_tasks_mtime = self._mtime(TASKS_FILE)
        write_log(f"Deleted task '{task['name']}'.")
        self.refresh_task_cards()

    def run_task_now(self, task):
        files = collect_folder_files(task["folder"], include_subfolders=task.get("include_subfolders", True))
        stamp = datetime.now().strftime("%Y-%m-%d %H:%M")

        if not files:
            update_task_status_on_disk(task["id"], f"{stamp} · No files found")
            self.tasks = load_tasks_from_disk()
            self.refresh_task_cards()
            messagebox.showinfo("No Files", f"No supported Excel or CSV files found in:\n{task['folder']}")
            return

        write_log(f"[Manual Trigger] Running '{task['name']}' on {len(files)} file(s)...")

        def done(stats):
            summary = f"{stamp} · Conv: {stats['converted']}, Skip: {stats['skipped']}, Err: {stats['errors']}"
            update_task_status_on_disk(task["id"], summary)
            write_log(f"[Manual Trigger] Finished '{task['name']}' — {summary}")

            def _ui():
                self.tasks = load_tasks_from_disk()
                self.refresh_task_cards()
                messagebox.showinfo("Task Completed", f"{task['name']}\n\n{summary}")

            self.after(0, _ui)

        def fail(err):
            update_task_status_on_disk(task["id"], f"{stamp} · Error")
            self.after(0, lambda: messagebox.showerror("Task Error", err))

        threading.Thread(
            target=execute_pipeline_batch,
            args=(
                files,
                task.get("steps", [".xlsm"]),
                task.get("retention_mode", "final_only"),
                task.get("delete_cols", ""),
                task.get("keep_cols", ""),
                True,
                done,
                fail,
            ),
            daemon=True,
        ).start()

    def refresh_task_cards(self):
        for w in self.tasks_scroll.winfo_children():
            w.destroy()

        if not self.tasks:
            empty = ctk.CTkFrame(
                self.tasks_scroll, fg_color="#FFFFFF", corner_radius=14, border_width=1, border_color="#E5E5EA"
            )
            empty.pack(fill="x", pady=16, padx=4)
            ctk.CTkLabel(
                empty,
                text="No scheduled tasks yet",
                font=("Segoe UI", 16, "bold"),
                text_color="#1D1D1F",
            ).pack(pady=(28, 4))
            ctk.CTkLabel(
                empty,
                text="Click '+ New Task' to automate any folder on a daily schedule — it runs even after you close the app.",
                font=("Segoe UI", 12),
                text_color="#6E6E73",
            ).pack(pady=(0, 28))
            return

        retention_labels = {
            "final_only": "Keep final only",
            "keep_converted": "Keep all steps",
            "keep_all": "Keep everything",
        }

        for task in self.tasks:
            card = ctk.CTkFrame(
                self.tasks_scroll,
                fg_color="#FFFFFF",
                corner_radius=12,
                border_width=1,
                border_color="#E5E5EA",
            )
            card.pack(fill="x", pady=6, padx=2)

            # Top Row: Title + Active Switch
            top_row = ctk.CTkFrame(card, fg_color="transparent")
            top_row.pack(fill="x", padx=16, pady=(12, 4))

            ctk.CTkLabel(
                top_row, text=task["name"], font=("Segoe UI", 15, "bold"), text_color="#1D1D1F"
            ).pack(side="left")

            sw_var = ctk.BooleanVar(value=task.get("enabled", True))
            ctk.CTkSwitch(
                top_row,
                text="Active",
                variable=sw_var,
                width=42,
                font=("Segoe UI", 12),
                command=lambda tid=task["id"], v=sw_var: self.toggle_task_enabled(tid, v.get()),
            ).pack(side="right")

            # Details
            ctk.CTkLabel(
                card,
                text=f"📁  {task['folder']}",
                font=("Segoe UI", 12),
                text_color="#3A3A3C",
            ).pack(anchor="w", padx=16, pady=(0, 4))

            flow_text = format_steps_arrow(task.get("steps", [".xlsm"]))
            keep_text = retention_labels.get(task.get("retention_mode", "final_only"), "")
            sched_text = (
                f"Daily at {', '.join(task.get('times', []))}"
                if task["mode"] == "Daily Times"
                else f"Every {task.get('interval_minutes', 60)} min(s)"
            )

            pill_row = ctk.CTkFrame(card, fg_color="transparent")
            pill_row.pack(fill="x", padx=16, pady=(2, 6))

            ctk.CTkLabel(
                pill_row,
                text=f"  {flow_text}  ",
                font=("Segoe UI", 11, "bold"),
                fg_color="#EEF5FF",
                text_color="#0052CC",
                corner_radius=6,
                height=24,
            ).pack(side="left", padx=(0, 8))

            ctk.CTkLabel(
                pill_row,
                text=f"  {keep_text}  ",
                font=("Segoe UI", 11),
                fg_color="#F2F2F7",
                text_color="#3A3A3C",
                corner_radius=6,
                height=24,
            ).pack(side="left", padx=(0, 8))

            ctk.CTkLabel(
                pill_row,
                text=f"⏰  {sched_text}",
                font=("Segoe UI", 11),
                text_color="#6E6E73",
            ).pack(side="left")

            # Bottom Row: Last Run + Action Buttons
            bottom = ctk.CTkFrame(card, fg_color="transparent")
            bottom.pack(fill="x", padx=16, pady=(4, 12))

            ctk.CTkLabel(
                bottom,
                text=f"Last run: {task.get('last_status', 'Never run')}",
                font=("Segoe UI", 11),
                text_color="#86868B",
            ).pack(side="left")

            ctk.CTkButton(
                bottom,
                text="Delete",
                width=68,
                height=28,
                font=("Segoe UI", 12),
                fg_color="#FFE8E8",
                text_color="#C62828",
                hover_color="#FFD4D4",
                command=lambda t=task: self.delete_task(t),
            ).pack(side="right", padx=(6, 0))

            ctk.CTkButton(
                bottom,
                text="Edit",
                width=66,
                height=28,
                font=("Segoe UI", 12),
                fg_color="#E5E5EA",
                text_color="#1D1D1F",
                hover_color="#D1D1D6",
                command=lambda t=task: self.open_edit_task_modal(t),
            ).pack(side="right", padx=(6, 0))

            ctk.CTkButton(
                bottom,
                text="Run Now",
                width=78,
                height=28,
                font=("Segoe UI", 12, "bold"),
                command=lambda t=task: self.run_task_now(t),
            ).pack(side="right")

    # ---------------------------------------------------------------------
    # PAGE 3: PERSISTENT ACTIVITY LOG
    # ---------------------------------------------------------------------

    def build_logs_page(self):
        page = ctk.CTkFrame(self.content_area, fg_color="transparent")
        self.pages["logs"] = page

        hdr = ctk.CTkFrame(page, fg_color="transparent")
        hdr.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(
            hdr, text="Activity Log", font=("Segoe UI", 24, "bold"), text_color="#1D1D1F"
        ).pack(side="left")

        ctk.CTkButton(
            hdr,
            text="Clear Log",
            width=90,
            height=32,
            fg_color="#E5E5EA",
            text_color="#1D1D1F",
            hover_color="#D1D1D6",
            command=self.clear_log_file,
        ).pack(side="right")

        self.log_box = ctk.CTkTextbox(
            page,
            font=("Consolas", 12),
            fg_color="#FFFFFF",
            text_color="#1D1D1F",
            border_width=1,
            border_color="#E5E5EA",
            corner_radius=12,
        )
        self.log_box.pack(fill="both", expand=True)
        self.refresh_log_view()

    def refresh_log_view(self):
        content = ""
        if os.path.exists(LOG_FILE):
            try:
                with open(LOG_FILE, "r", encoding="utf-8") as f:
                    content = f.read()
            except Exception:
                pass
        if not content:
            content = "No activity yet. Background and manual conversions will appear here.\n"

        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.insert("end", content)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def clear_log_file(self):
        try:
            with open(LOG_FILE, "w", encoding="utf-8") as f:
                f.write("")
        except Exception:
            pass
        self.refresh_log_view()

    # ---------------------------------------------------------------------
    # LIVE POLLING FOR BACKGROUND TASK UPDATES
    # ---------------------------------------------------------------------

    def poll_background_updates(self):
        t_mtime = self._mtime(TASKS_FILE)
        if t_mtime != self.last_tasks_mtime:
            self.last_tasks_mtime = t_mtime
            self.tasks = load_tasks_from_disk()
            if self.current_page == "scheduler":
                self.refresh_task_cards()

        l_mtime = self._mtime(LOG_FILE)
        if l_mtime != self.last_log_mtime:
            self.last_log_mtime = l_mtime
            if self.current_page == "logs":
                self.refresh_log_view()

        self.after(3000, self.poll_background_updates)


# -------------------------------------------------------------------------
# ENTRY POINT (GUI OR SILENT BACKGROUND TASK)
# -------------------------------------------------------------------------

if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--run-task":
        run_headless_task(sys.argv[2])
    else:
        app = DataConverterProApp()
        app.mainloop()
