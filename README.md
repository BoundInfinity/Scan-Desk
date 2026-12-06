# ScanDesk 🖨️

ScanDesk is a generic Windows Image Acquisition (WIA) Scan-to-PDF utility that provides both a command-line interface (CLI) and a premium Streamlit-based Web UI. It allows you to scan single or multiple pages from any WIA-compatible scanning device, adjust properties, order/rotate pages, and compile them into a high-quality PDF.

![ScanDesk Web UI](documentation/pictures/scan-desk-ui-1.png)

---

## 📂 Folder Structure

```text
Scan-Desk/
├── .gitignore             # Git ignore file for Python & Streamlit
├── pyproject.toml         # Project metadata, dependencies, and entrypoints
├── uv.lock                # Locked dependencies (for uv installer)
├── requirements.txt       # Flat requirements file for pip installation fallback
├── .githooks/             # Shared Git hooks
│   └── pre-commit         # Automatically runs image metadata stripping
├── scripts/               # Development utility scripts
│   └── strip_meta.py      # Cleans EXIF/metadata from screenshots recursively
├── src/
│   └── scandesk/          # Primary application package
│       ├── __init__.py    # Package initialization
│       ├── app.py         # Streamlit Web UI implementation
│       ├── cli.py         # Command-line interface & launch handlers
│       └── core.py        # Core WIA scan wrapper & PDF compilation logic
└── tests/                 # Unit test suite
    ├── __init__.py
    ├── test_cli.py        # CLI arguments and launcher tests
    └── test_core.py       # Core logic mocking & property unit tests
```

---

## 🛠️ Prerequisites

To run this application, your system must meet the following requirements:

1. **Operating System**: **Windows** (Windows 10/11) is required. The scanning backend relies on the **Windows Image Acquisition (WIA)** API via COM interfaces.
2. **Python**: **Python 3.12 or higher** installed.
3. **Hardware / Drivers**: A WIA-compatible scanner (flatbed or document feeder) must be plugged in, powered on, and correctly recognized by Windows.
4. **Project Dependencies**: 
   - `pywin32` (Windows API integration)
   - `Pillow` (Image processing and PDF compilation)
   - `streamlit` (Interactive Web UI dashboard)

---

## 🚀 Running the Application with `uv`

`uv` is the recommended fast Python package and tool manager. Note that `uv` does not come pre-installed with Python and must be installed separately.

### Installing `uv` on Windows
If you do not have `uv` installed, run one of the following commands in PowerShell:

- **Via Installer Script (Recommended)**:
  ```powershell
  powershell -c "irm https://astral.sh/uv/install.ps1 | iex"
  ```
- **Via Windows Package Manager (`winget`)**:
  ```powershell
  winget install astral-sh.uv
  ```
- **Via `pip` (If Python is already installed)**:
  ```powershell
  pip install uv
  ```

*(Once `uv` is installed, it can also automatically download and manage Python versions for you, e.g., via `uv python install`).*

---

### Running Commands

Use the following commands to install, run, and test ScanDesk:

### 1. Sync Dependencies
Installs dependencies and sets up the local virtual environment:
```powershell
uv sync
```

### 2. Start the Interactive Web UI
Launch the local Streamlit dashboard (default browser interface at `http://localhost:8501`):
```powershell
uv run scandesk-gui
# or:
uv run scandesk --webui
```

### 3. Run via Command-line Interface (CLI)
You can perform scans directly from your terminal:
- **List available scanner devices**:
  ```powershell
  uv run scandesk --list
  ```
- **Scan using Windows Native Dialog (Recommended for preview/cropping)**:
  ```powershell
  uv run scandesk --native --output scan_output.pdf
  ```
- **Scan silently (Headless programmatic scan)**:
  ```powershell
  uv run scandesk --silent --dpi 300 --mode color --source flatbed --output scan_silent.pdf
  ```

### 4. Run Unit Tests
To test cli arguments and core functionalities without opening device COM handles:
```powershell
uv run python -m pytest
```

### 5. Build Distribution Packages
Build source distribution and wheel packages:
```powershell
uv build
```

### 6. Enable Shared Git Hooks (Recommended)
This repository includes a shared pre-commit hook that automatically strips metadata (GPS, EXIF, dates, camera info) from any image files (e.g., in `documentation/pictures`) before they are committed to Git.

To enable the shared hooks locally, run:
```powershell
git config core.hooksPath .githooks
```

---

## 🐍 Running with `pip` / `venv` (Alternative)

If you prefer not to use `uv`, you can run ScanDesk with Python's built-in `venv` and `pip`:

1. **Create and activate a virtual environment**:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

2. **Install the package (editable mode)**:
   ```powershell
   pip install -e .
   ```
   *(Alternatively, install raw dependencies via `pip install -r requirements.txt`.)*

3. **Run the Web UI or CLI**:
   ```powershell
   # Start the Streamlit Web UI (http://localhost:8501)
   scandesk-gui

   # Or run CLI commands
   scandesk --list
   scandesk --native --output scan_output.pdf
   ```

---

## 🧩 Component Overview

ScanDesk is divided into three distinct layers:

### 1. The Core Backend (`core.py`)
Located in [src/scandesk/core.py](src/scandesk/core.py), this acts as the hardware-interaction layer:
* **WIA COM API Dispatcher**: Uses `win32com.client` to interface with the Windows `WIA.DeviceManager`.
* **Scanner Discovery**: Queries and retrieves all connected scanner device metadata.
* **Property Configurations**: Programmatically adjusts properties on the scanner hardware, such as DPI (resolution), Color Intent, feeder vs. flatbed sources, brightness, and contrast.
* **PDF Compiler**: Takes a list of page images (PNG/BMP), handles transparent/RGBA to RGB conversions, and writes them into a unified PDF at the original DPI scaling.

### 2. The Command-line Interface (`cli.py`)
Located in [src/scandesk/cli.py](src/scandesk/cli.py), this coordinates direct invocation parameters:
* **CLI Parser**: Leverages Python's standard `argparse` to handle scanning parameters (`--list`, `--native`, `--silent`, `--webui`, `--dpi`, `--mode`, `--source`, etc.).
* **Process Launcher**: Starts the Web UI subprocess using the active Python interpreter, preventing path resolution/trampoline errors on Windows environments.

### 3. The Web UI (`app.py`)
Located in [src/scandesk/app.py](src/scandesk/app.py), this provides a modern Streamlit interface:
* **Controls Sidebar**: Hosts selectors for scanner hardware, DPI resolution, color modes, document source, and advanced brightness/contrast adjustments.
* **Live Gallery Viewer**: Allows visual management of scanned sheets. Users can reorder pages using movement buttons (`◀` / `▶`), rotate misaligned pages by 90-degree increments (`↺` / `↻`), or delete bad sheets.
* **Export Engine**: Builds a real-time preview document and lets the user download the combined file via a standard browser file downloader.
