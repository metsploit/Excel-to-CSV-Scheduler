# Data Converter Pro (Excel to CSV Scheduler)

A Windows app that converts Excel files to CSV in the background, removes columns you don't need, and can run on a schedule.

## The Problem
Excel files arrive from clients and vendors, but tools like Power Query work better with lean CSV files. Opening each file, deleting unneeded columns and saving as CSV by hand is repetitive, slow and easy to forget.

## The Solution
Data Converter Pro automates that routine. Convert files on demand with Quick Convert, or create scheduled tasks that process a folder automatically, even when the app is closed.

## Features
- Quick Convert for selected files or a whole folder
- Scheduled Tasks that run through Windows Task Scheduler (no admin rights needed)
- Daily Times mode (including a 5x/day preset) or Repeat Interval mode
- Chain conversion steps in order: `.xlsx` -> `.xlsm` -> `.csv`
- Delete-only or keep-only column filtering by letter (e.g. `A, C`)
- Optional subfolder scanning
- Three cleanup modes: Keep Final Only, Keep All Steps, Keep Everything
- Skips files whose output is already up to date on scheduled runs
- Pause/resume, edit, delete and Run Now for each task
- Last-run status per task and a persistent activity log

## How It Works
1. You choose files or a folder, the output formats, optional columns and a cleanup mode.
2. The app opens each file in hidden desktop Excel.
3. Columns are removed or kept, and the next format is saved.
4. Leftover files are cleaned up according to your cleanup mode.
5. For scheduled tasks, Windows Task Scheduler launches the script in the background at your chosen times.

## Logic
**Supported input:** `.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.csv`. Temporary Excel files starting with `~$` are ignored. Output formats are `.xlsx`, `.xlsm` and `.csv`.

**Step chain.** Selected formats always run in the fixed order `.xlsx` -> `.xlsm` -> `.csv`. If the file is already in one of the chosen formats, only the later steps run. Example: with all three selected, an `.xlsx` file runs `.xlsm` then `.csv`.

**Processing order.** Files are sorted so `.xls`, `.xlsb` and `.xlsx` run before `.xlsm` and `.csv`. If several files share the same base name, only the first is processed in that run; the rest are skipped.

**Skip rules.** A file is skipped when:
- it is already in the final output format,
- its base name was already processed in this run,
- (scheduled runs) the final output already exists and is not older than the source file.

**Excel handling.**
- Excel runs hidden via COM, with alerts, screen updating and events off, and macros disabled during automation.
- Workbooks open with `UpdateLinks=0` and `CorruptLoad=1` (repair mode).
- A file that cannot be opened, or an output that cannot be overwritten, is counted as an error and logged.
- Existing output files with the same name are replaced.

**Column filtering.**
- Applied once, on the first conversion step, to every visible sheet.
- **Keep ONLY** deletes every column not listed. **Delete ONLY** deletes the listed columns. Letters refer to the original column positions.
- If both are filled, Keep ONLY takes priority (the UI clears one when you type in the other).

**CSV preparation.**
- Sheet names are made safe: forbidden characters become `-` and names are cut to 31 characters.
- A CSV holds one sheet, so the tool activates the visible sheet with the most cells (rows x columns after filtering).
- Formulas, formatting and other sheets are not preserved.

**Cleanup modes.**
- **Keep Final Only:** deletes the original and all intermediate files; only the final output stays.
- **Keep All Steps:** deletes the original (unless it is one of the chosen formats), keeps every converted step.
- **Keep Everything:** deletes nothing.

**Concurrency.** A lock file (`.excel_com.lock`) ensures only one Excel conversion runs at a time across the app and background tasks. It waits up to 300 seconds, and a lock older than 1800 seconds is treated as abandoned.

**Scheduling.**
- Each task is registered in Windows Task Scheduler as `DataConverterPro_<task id>` and runs the script with `--run-task <id>` (using `pythonw.exe` when available, so no console window appears).
- Daily Times mode creates one daily trigger per time. Repeat Interval mode creates a daily trigger that repeats every N minutes for a day.
- Tasks run hidden, with the logged-in user's interactive token, and queue if a previous run is still active.
- Missed runs are not caught up. The computer must be on and you must be logged in.
- Each run re-reads the task from `converter_tasks.json`, so paused tasks are skipped and edits take effect.

**Storage.**
- `converter_tasks.json`: task definitions and last status (saved atomically via a temp file).
- `converter_activity.log`: timestamped log of conversions and errors.
- Both live next to the script (or the executable).

**Status.** Each run records `Conv`, `Skip` and `Err` counts, shown on the task card and in the log.

## Installation
1. Install Python on Windows.
2. Install the dependencies:
   ```
   pip install -r requirements.txt
   ```

## How to Use
1. Start the app:
   ```
   python Excel_converter_V5.py
   ```
2. **Quick Convert:** select files or a folder, tick the output formats, optionally enter columns, choose a cleanup mode, then confirm.
3. **Scheduled Tasks:** click **+ New Task**, choose a folder, schedule, columns and formats, then **Create & Schedule Task**. The task keeps running after you close the app.
4. Use **Activity Log** to review what happened.

## Requirements
- Windows
- Microsoft Excel (desktop version)
- Python 3 with Tkinter
- `pywin32`, `customtkinter` (see `requirements.txt`)

## Screenshots
_Add screenshots here: Quick Convert, Scheduled Tasks, Activity Log._

## Limitations
- Windows and desktop Excel only.
- Scheduled tasks need you to be logged in and don't catch up on missed runs.
- CSV output contains one sheet and no formulas or formatting.
- Keep Final Only deletes the original file.
- If you move the script, edit and re-save your tasks so Task Scheduler points to the new path.
- Non-English character handling in the CSV output has not been verified.

## License
_Not specified yet._
