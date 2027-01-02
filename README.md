# SheetGrid Studio

A frameless desktop application that wraps an Excel workbook-splitting engine in a glassmorphic **web UI (`pywebview`)** while running heavy indexing and export jobs in a separate worker process.

## How the UI & App Architecture Work
- **Browser-based desktop shell:** Uses `pywebview` with a custom HTML/CSS/JS interface (Light/Dark themes, frameless window controls, drag/resize via `ctypes` on Windows) instead of exposing a raw desktop window.
- **Hidden core bridge:** Drives the underlying `AutoReportApp` core invisibly off-taskbar and syncs state/commands through a JSON snapshot and queue bridge.
- **Non-blocking multiprocessing:** Offloads workbook loading, header scanning, column-value loading, and export pipelines to `multiprocessing` workers so UI animations stay responsive.

## Key Features
- **Multi-workbook & worksheet selection:** Add workbooks, choose an output folder, open the destination directory, and lock selected worksheets[cite: 3].
- **Partitioning controls:** Lock a partition column, select/clear/lock partition values, and configure blank-column and formula handling[cite: 3].
- **Two-stage progress & activity log:** Tracks indexing/grouping and workbook creation with abort, reset, and log-clearing controls[cite: 3].
- **Cleaner Excel exports:** Overrides `Workbook.save` with `CleanWorkbook` to strip conditional formatting from blank cells and translate formulas across shifted ranges[cite: 3].

## Setup & Packaging
- **Dependencies:** `pywebview`, `customtkinter`, `openpyxl`, `pillow`, `pyinstaller`[cite: 3]
- **Run from source:**
  ```bash py -3.15 -m PyInstaller --onefile --windowed --collect-all customtkinter Splitter_V8_0_Glass.py
 
