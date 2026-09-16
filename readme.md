# Semiconductor Testing System (TestSystem)

This repository contains tools for testing and flashing various semiconductor matching network assemblies.

---

## Workspace Structure

The project is organized into two independent client applications that share a single canonical source of truth for configurations, firmware binaries, and brand assets:

```text
TestSystem/
├── config.json               # Canonical configuration for all 12 assemblies
├── firmware/                 # Canonical firmware hex binaries
├── logo.ico                  # High-resolution multi-frame app icon
├── logo_dark.png             # Theme-adaptive dark logo asset
├── logo_light.png            # Theme-adaptive light logo asset
├── OrbitandSkyline.jpg       # Splash screen branding asset
├── requirements.txt          # Root Python dependencies
├── LOGIC_EXPLANATION.md      # Deep-dive architecture and UART protocol documentation
│
├── current_app/              # Original Classic Tkinter Application
│   ├── main.py               # Splash screen and launcher
│   ├── selection_window.py   # Searchable assembly selection dialog
│   ├── test_dashboard.py     # Main testing dashboard and Excel export
│   ├── gui_flasher.py        # STM32 flashing helper
│   ├── test_station.py       # Console flashing & test runner
│   ├── main.spec             # PyInstaller spec for current_app
│   └── GuiDataTransmission.spec
│
└── customtkinter_app/        # Modern CustomTkinter Application ("AssemblyCheck Pro")
    ├── main.py               # Splash screen and launcher
    ├── dashboard.py          # Unified modern dashboard with dark/light themes & search
    ├── main.spec             # PyInstaller spec for AssemblyCheck Pro
    └── README.md             # CustomTkinter app documentation
```

---

## Prerequisites

1. **Python 3.10+**: Ensure Python is installed with the **"Add Python to PATH"** option checked.
2. **STM32CubeProgrammer**: Required for firmware flashing via ST-LINK or USB.
   - Download from [STMicroelectronics official website](https://www.st.com/en/development-tools/stm32cubeprog.html).

---

## Installation

Install required Python dependencies from the root directory:

```bash
pip install -r requirements.txt
```

*(For `customtkinter_app`, run `pip install customtkinter` if not already installed).*

---

## Running the Applications

### Option A: Classic Tkinter Application (`current_app`)
```bash
python current_app/main.py
```
*Or navigate into `current_app` and run:*
```bash
cd current_app
python main.py
```

### Option B: Modern CustomTkinter Application (`customtkinter_app`)
```bash
python customtkinter_app/main.py
```
*Or navigate into `customtkinter_app` and run:*
```bash
cd customtkinter_app
python main.py
```

---

## Building Standalone Executables (.exe)

Both applications include an automated `build.py` script that verifies PyInstaller, bundles the shared `config.json` and `firmware/` directory, and generates a standalone Windows `.exe`:

- **Build Modern App (`AssemblyCheck Pro`)** [Recommended]:
  ```bash
  cd customtkinter_app
  python build.py
  ```
  Output executable: `customtkinter_app/dist/AssemblyCheckPro.exe`

- **Build Classic App (`Match Network Analyzer`)**:
  ```bash
  cd current_app
  python build.py
  ```
  Output executable: `current_app/dist/main.exe`

*(You can also double-click `build.py` directly in Windows File Explorer).*