# Walkthrough: TestSystem Executable Building & Directory Structure

---

## 1. Automated Build Scripts

To make building standalone executables effortless without cluttering the root directory with Python scripts, dedicated `build.py` scripts have been created inside each application folder:

1. **[customtkinter_app/build.py](file:///c:/Users/adity/Desktop/TestSystem/customtkinter_app/build.py)**
   - Automatically builds `AssemblyCheckPro.exe` into `customtkinter_app/dist/`.
   - Packages `customtkinter`, `pillow`, `pyserial`, `openpyxl`, `config.json`, `firmware/`, and brand assets.
   - Run via:
     ```bash
     cd customtkinter_app
     python build.py
     ```
     *(Or double-click `build.py` in Windows File Explorer).*

2. **[current_app/build.py](file:///c:/Users/adity/Desktop/TestSystem/current_app/build.py)**
   - Automatically builds `main.exe` into `current_app/dist/`.
   - Packages Tkinter application, `config.json`, `firmware/`, and brand assets.
   - Run via:
     ```bash
     cd current_app
     python build.py
     ```
     *(Or double-click `build.py` in Windows File Explorer).*

---

## 2. Directory Layout

The workspace root remains clean, housing only the shared canonical assets, documentation, and two application folders:

```text
TestSystem/
├── config.json                 # Shared canonical config (single source of truth)
├── firmware/                   # Shared firmware binaries (.hex)
├── logo.ico / logo_*.png       # Shared branding
├── OrbitandSkyline.jpg         # Splash screen asset
├── requirements.txt
├── LOGIC_EXPLANATION.md
├── readme.md                   # Updated setup & build instructions
│
├── current_app/                # Classic Tkinter app
│   ├── build.py                # One-click builder script
│   ├── main.py                 # Launcher
│   ├── selection_window.py     # Searchable assembly selection
│   ├── test_dashboard.py       # Main test station & report generator
│   ├── gui_flasher.py          # Flashing backend
│   ├── test_station.py         # Console flasher
│   ├── main.spec               # PyInstaller spec
│   └── dist/main.exe           # Built standalone executable (~28 MB)
│
└── customtkinter_app/          # Modern CustomTkinter app
    ├── build.py                # One-click builder script
    ├── main.py                 # Launcher & animated splash
    ├── dashboard.py            # Modern single-window UI with search
    ├── main.spec               # PyInstaller spec
    └── dist/AssemblyCheckPro.exe # Built standalone executable (~28.8 MB)
```

---

## 3. How to Deploy to Another PC

1. Copy the generated `.exe` (`AssemblyCheckPro.exe` or `main.exe`) to any Windows PC.
2. The target PC does **not** need Python installed.
3. If firmware flashing is required on the target PC, ensure [STM32CubeProgrammer](https://www.st.com/en/development-tools/stm32cubeprog.html) is installed so that ST-LINK drivers and `STM32_Programmer_CLI.exe` are available.
