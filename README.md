# Python to App Builder 🚀
PyInstaller desktop wrapper

Desktop app that packages Python scripts (`.py` / `.pyw`) into standalone Windows executables through a frameless glassmorphism web UI (`pywebview` + Python backend).

## Key Features
- 🎨 Frameless glassmorphism interface with dark/light theme toggling, live particle canvas, and custom window dragging, minimize, maximize, and close controls
- 🔒 Lock-before-build workflow with drag-and-drop script selection, custom executable naming, one-file/console toggles, and 256×256 transparent icon padding/conversion (`.ico` with 16–256px sizes)
- 📁 Per-app output organization (`build`, `dist`, `spec` subfolders) plus persistent user preferences (`output_dir` and `theme`) saved in `config.json`
- 📊 Real-time build status, percentage progress, elapsed timer, live PyInstaller log streaming, and one-click folder/executable launching
- ⚡ Background threading keeps the UI responsive and cleanly terminates active child build processes on window close

## Requirements & Setup
- Python with `pywebview` and `Pillow` installed to run the builder UI
- A target Python environment with `PyInstaller` installed (`python -m pip install pyinstaller`) for compiling scripts
- Windows desktop environment for native `user32` window controls and `os.startfile` launching

## Workflow
1. Select or drag-and-drop a `.py` or `.pyw` script.
2. Configure the optional app name, build toggles, and icon, then choose an output folder.
3. Lock settings to enable the build, monitor live logs and progress, and run the generated `.exe`.

`Python` `pywebview` `PyInstaller` `Pillow` `Desktop app`
```[cite: 1]
