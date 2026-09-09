# AssemblyCheck Pro - Next-Gen Semiconductor Verification Suite

A modern, professional desktop test station interface built with **CustomTkinter** for automated testing, calibrating, and flashing semiconductor assemblies.

---

## Key Features

1. **Unified Single-Window Interface**:
   - No disconnected popups. The active matching network is selectable in real-time directly from the top navigation bar.
   - Instantly switches parameter thresholds, firmware target paths, and test definitions.
2. **Modern Windows 11 Fluent Theme**:
   - Elevated dark/light cards with rounded corners.
   - High-contrast typography and clean visual hierarchy.
   - Instant Dark / Light / System appearance mode toggle.
3. **Hardware Status Badges**:
   - Live connection indicator: `● COMx Connected` (Emerald Green) vs `● Disconnected` (Red).
   - Dynamic flash & test state indicators (`● Flashing...` in Amber).
4. **Parametric Test Table**:
   - Clean scrollable table with Min, Measured, Max, and rounded `PASS` / `FAIL` / `PENDING` verdict pills.
   - Real-time pass/fail score counter (`X / Y Passed`).
5. **Precision Matcher Sliders**:
   - Custom styled sliders with 50ms debounced serial dispatch (`CMD:SET_M1`, `CMD:SET_M2`).
   - Numerical percentage readout badges (`0% - 100%`).
6. **Observation Terminal**:
   - Monospace dark console with timestamps (`[HH:MM:SS]`), autoscroll, and one-click log clear.
7. **Threaded Firmware Flashing & Auto-Reconnect**:
   - Uses `STM32_Programmer_CLI.exe` in a background worker thread.
   - Confirmation safety prompt before flashing.
   - Automatically pauses serial, flashes microcontroller, and re-establishes live telemetry upon reboot.
8. **Export Test Report**:
   - Exports styled `.xlsx` reports with pass/fail styling and formatted headers using `openpyxl`.

---

## How to Run

1. **Install Dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

2. **Launch the Application**:
   ```bash
   python main.py
   ```

---

## How to Build Standalone Windows .exe

To compile a standalone `.exe` using PyInstaller:

```bash
pyinstaller main.spec
```

The output executable will be created in the `dist/` directory.
