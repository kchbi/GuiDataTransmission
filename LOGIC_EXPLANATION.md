# Match Network Analyzer (GuiDataTransmission) - Application Logic & Function Reference

This document explains the end-to-end architecture, lifecycle, execution flow, data pipelines, and a detailed function-by-function reference of the **Match Network Analyzer** system.

---

## 1. High-Level Architecture & Lifecycle

The application operates as a desktop test station with an asynchronous multithreaded architecture to ensure the Tkinter GUI remains responsive while performing blocking I/O (UART serial communication and ST-Link firmware flashing).

```mermaid
flowchart TD
    subgraph P1 ["Phase 1: Application Boot"]
        Start(["User runs main.py"]) --> MP_Main["main.py: __main__"]
        MP_Main --> MP_Res["resource_path()"]
        MP_Main --> MP_SplashInit["SplashScreen.__init__()"]
        MP_SplashInit -->|"Wait 3000ms"| MP_SplashClose["SplashScreen.close_splash()"]
        MP_SplashClose --> MP_LaunchMain["launch_main_application()"]
    end

    subgraph P2 ["Phase 2: Assembly Selection"]
        MP_LaunchMain --> SW_Init["SelectionWindow.__init__()"]
        SW_Init --> SW_Widgets["SelectionWindow.create_widgets()"]
        SW_Widgets -->|"User selects model"| SW_Open["SelectionWindow.open_dashboard()"]
    end

    subgraph P3 ["Phase 3: Testing & Flashing Dashboard"]
        SW_Open --> TD_Init["TestDashboardApp.__init__()"]
        TD_Init --> TD_Widgets["TestDashboardApp.create_widgets()"]
        TD_Init --> TD_Populate["TestDashboardApp.populate_table()"]
        TD_Init --> TD_Ports["TestDashboardApp.update_serial_ports()"]
        TD_Init --> TD_QProcess["TestDashboardApp.process_queue()"]
        
        TD_Widgets --> TD_Controls["_create_control_panel()"]
        TD_Widgets --> TD_Table["_create_data_table()"]
        TD_Widgets --> TD_Matcher["_create_matcher_panel()"]
    end

    subgraph P4 ["Phase 4: Runtime User Interactions"]
        TD_Controls -->|"Toggle Connect"| TD_Conn["toggle_serial_connection()"]
        TD_Conn -->|"Open Port"| TD_StartSer["start_serial()"]
        TD_StartSer -->|"Spawn Thread"| TD_ReadSer["read_serial_data()"]
        TD_ReadSer -->|"Put Line"| GUI_Queue[("gui_queue")]
        GUI_Queue -->|"Read Line"| TD_QProcess
        TD_QProcess -->|"DATA packet"| TD_UpdateTable["update_table()"]

        TD_Controls -->|"Perform Test"| TD_PerformTest["perform_test()"]
        TD_Controls -->|"Corner Configs"| TD_Corner["_send_command()"]
        TD_Matcher -->|"Slider moved"| TD_MatcherMove["on_matcher_change()"]

        TD_Controls -->|"Flash Firmware"| TD_Flash["flash_firmware()"]
        TD_Flash -->|"Subprocess"| STM32["STM32_Programmer_CLI.exe"]
        TD_Flash -->|"Auto-reconnect"| TD_Reconn["reconnect_serial()"]

        TD_Controls -->|"Export Report"| TD_Export["export_report()"]
        TD_Controls -->|"Close Window"| TD_Close["on_closing()"]
    end
```

### Visual Overview (Text / ASCII Diagram)

```text
[ User runs main.py ]
         │
         ▼
[ SplashScreen (3s) ] ───► [ SelectionWindow ]
                                  │ (User picks assembly)
                                  ▼
                    [ TestDashboardApp ]
                     ┌────────────┴────────────┐
                     ▼                         ▼
         [ Serial Communication ]      [ STM32 Flasher ]
         • 115200 Baud UART            • STM32_Programmer_CLI.exe
         • Background Thread           • Background Worker Thread
         • Telemetry (DATA,...)        • Auto-Reconnects Serial
         • Pass/Fail Highlighting
```

---

## 2. Detailed Execution Flow & Touched Functions

Below is the chronological sequence of user actions and the exact functions touched at each stage.

### Phase 1: Application Boot & Splash Screen (`main.py`)

1. **`__main__` entry point**
   - Initializes `root = tk.Tk()`.
   - Calls **`resource_path("logo.ico")`** to locate the application icon (handling both standard execution and PyInstaller `sys._MEIPASS` bundle extraction).
   - Sets window icon via `root.iconbitmap(...)`.
   - Creates the **`SplashScreen(root, on_close=main_app_launcher)`** instance.
   - Starts `root.mainloop()`.
2. **`SplashScreen.__init__(root, on_close)`**
   - Hides the primary root window (`root.withdraw()`).
   - Creates a borderless `tk.Toplevel` (`overrideredirect(True)`).
   - Calls **`resource_path("OrbitandSkyline.jpg")`** to load the company logo, scales it with Pillow (`Image.Resampling.LANCZOS`), and adds the "Loading Match Network Analyzer..." text.
   - Centers the splash screen based on monitor dimensions (`winfo_screenwidth()`, `winfo_screenheight()`).
   - Schedules closure in 3000ms via `self.splash_window.after(3000, self.close_splash)`.
3. **`SplashScreen.close_splash()`**
   - Destroys the splash window (`self.splash_window.destroy()`).
   - Invokes the `self.on_close` callback.
4. **`launch_main_application(root)`**
   - Instantiates **`SelectionWindow(root)`**.
   - Restores main window visibility with `root.deiconify()`.

---

### Phase 2: Assembly Selection (`selection_window.py`)

1. **`SelectionWindow.__init__(root)`**
   - Configures title ("Select an Option") and geometry (300x400).
   - Loads and parses `config.json` via **`gui_flasher.resource_path("config.json")`**.
   - Calls **`self.create_widgets()`**.
2. **`SelectionWindow.create_widgets()`**
   - Creates a `tk.Listbox`.
   - Reads `self.config.get("assemblies", {}).keys()` and inserts each assembly name into the listbox.
   - Binds the **"Select"** button to **`self.open_dashboard`** and **"Cancel"** to `self.root.quit`.
3. **`SelectionWindow.open_dashboard()`**
   - Reads selected index with `self.listbox.curselection()`. If empty, shows warning dialog.
   - Hides `self.root.withdraw()`.
   - Creates a new `tk.Toplevel(self.root)`.
   - Instantiates **`TestDashboardApp(dashboard_window, self.config, selected_assembly_name)`**.

---

### Phase 3: Dashboard Setup & Initialization (`test_dashboard.py`)

1. **`TestDashboardApp.__init__(root, config, assembly_name)`**
   - Validates that `assembly_name` exists in `config["assemblies"]`.
   - Initializes Tkinter variables (`matcher1_var`, `matcher2_var`), state flags (`is_running = False`), and thread-safe queue (`self.gui_queue = queue.Queue()`).
   - Calls layout setup methods:
     - **`self.create_widgets()`**
     - **`self.populate_table()`**
     - **`self.update_serial_ports()`**
   - Starts queue processing loop: `self.root.after(100, self.process_queue)`.
   - Binds window close protocol (`WM_DELETE_WINDOW`) to **`self.on_closing`**.
2. **`TestDashboardApp.create_widgets()`**
   - Divides the window into a 2-column layout (40% Controls / 60% Results).
   - Invokes sub-builders:
     - **`self._create_control_panel(main)`**
     - **`self._create_data_table(main)`**
     - **`self._create_matcher_panel(main)`**
   - Configures Treeview tags: `#FFC0CB` (pink) for `fail`, `#90EE90` (green) for `pass`.
3. **`TestDashboardApp._create_control_panel(parent)`**
   - Creates COM port selection combobox and Connect button (`toggle_serial_connection`).
   - Adds "Perform Test", "Stop Test", and 4 Corner Config buttons (`CMD:CONFIG1` through `CMD:CONFIG4`).
   - Adds "Flash Firmware" and "Export Test Report" buttons.
   - Embeds the Observation Window (`scrolledtext.ScrolledText`).
4. **`TestDashboardApp._create_data_table(parent)`**
   - Creates a `ttk.Treeview` with columns: `("Test Parameter", "Min", "Measured", "Max")`.
5. **`TestDashboardApp._create_matcher_panel(parent)`**
   - Creates Matcher 1 and Matcher 2 horizontal sliders (0–100).
   - Hooks changes to **`self.on_matcher1_change`** and **`self.on_matcher2_change`**.
6. **`TestDashboardApp.populate_table()`**
   - Loops through `self.assembly_config.get('parameters', [])`.
   - Inserts each parameter with placeholders (`---` for Measured).
   - Builds `self.item_map[param_name] = item_id` for fast $O(1)$ row lookups during testing.
7. **`TestDashboardApp.update_serial_ports()`**
   - Queries available system COM ports using `serial.tools.list_ports.comports()`.
   - Updates `self.port_combo["values"]`.

---

### Phase 4: Serial Communication & Telemetry Processing

1. **`TestDashboardApp.toggle_serial_connection()`**
   - Checks if port is open; toggles between **`self.stop_serial()`** and **`self.start_serial()`**.
2. **`TestDashboardApp.start_serial()`**
   - Opens `serial.Serial(port, 115200, timeout=1)`.
   - Sets `self.is_running = True`.
   - Spawns a daemon thread executing **`self.read_serial_data`**.
   - Changes connect button label to "Disconnect".
3. **`TestDashboardApp.read_serial_data()` [Background Thread]**
   - Loops continuously while `self.is_running` is true and port is open.
   - Reads incoming UART lines: `line = self.serial_port.readline().decode(errors='ignore').strip()`.
   - Sends lines to main thread safely via `self.gui_queue.put(line)`.
4. **`TestDashboardApp.process_queue()` [Tkinter GUI Loop, every 100ms]**
   - Drains `self.gui_queue`:
     - Calls **`self.log_to_monitor(line)`** to append raw output into the Observation Window.
     - Checks if line starts with `"DATA,"`.
     - If so, extracts comma-separated values and calls **`self.update_table(values)`**.
   - Re-arms itself via `self.root.after(100, self.process_queue)`.
5. **`TestDashboardApp.update_table(values)`**
   - Matches raw telemetry items with expected parameters defined in `config.json`.
   - Converts raw integer units to engineering floats: $\text{val} = \frac{\text{raw}}{1000.0}$.
   - Updates Treeview row:
     - Sets "Measured" column to formatted string (`{val:.3f}`).
     - Compares against range: `float(p['min']) <= val <= float(p['max'])`.
     - Tags row as `'pass'` (green) or `'fail'` (pink).
6. **`TestDashboardApp.stop_serial()`**
   - Sets `self.is_running = False`.
   - Closes serial port and sets `self.serial_port = None`.
   - Resets connect button label to "Connect".

---

### Phase 5: Hardware Control & Matcher Positioning

1. **`TestDashboardApp._send_command(cmd)`**
   - Writes command to serial port with newline: `self.serial_port.write((cmd + '\n').encode())`.
2. **`TestDashboardApp.perform_test()`**
   - Calls `self._send_command("CMD:PERFORM_TEST")`.
3. **`TestDashboardApp.stop_test()`**
   - Calls `self._send_command("CMD:STOP_TEST")`.
4. **Corner Config Buttons**
   - Sends `CMD:CONFIG1` through `CMD:CONFIG4`.
5. **`TestDashboardApp.on_matcher1_change(value)` & `on_matcher2_change(value)`**
   - Implements **50ms debounce logic** using `root.after_cancel()` and `root.after(50, ...)` to prevent flooding the microcontroller with UART commands while dragging sliders.
   - Dispatches `CMD:SET_M1 {value}` and `CMD:SET_M2 {value}`.

---

### Phase 6: Firmware Flashing Subsystem

1. **`TestDashboardApp.flash_firmware()`**
   - Resolves firmware hex path via **`resource_path(self.assembly_config['firmwareFile'])`**.
   - Formats `flashCommand` template with quoted firmware path.
   - Saves active COM port in `saved_port`.
   - Defines inner helper functions:
     - **`log(message)`**: Thread-safe GUI logger invoking `self.log_to_monitor`.
     - **`reconnect_serial(retries=5)`**: Automatically waits and polls the serial port after MCU reboot to restore live telemetry.
     - **`run()`**:
       1. Disconnects and releases the serial port.
       2. Executes `subprocess.run(cmd, shell=True, capture_output=True, text=True, encoding="latin-1")`.
       3. Streams CLI stdout/stderr to Observation Window.
       4. If return code == 0, prints Success and calls `reconnect_serial()`.
   - Launches `run()` in a background worker thread: `threading.Thread(target=run, daemon=True).start()`.

---

### Phase 7: Reporting & Export

1. **`TestDashboardApp.export_report()`**
   - Reads all items and values currently in `self.data_table`.
   - Prompts the user with `filedialog.asksaveasfilename(defaultextension=".xlsx")`.
   - Uses `openpyxl` to build an Excel workbook:
     - Formats header row with bold font: `["Test Parameter", "Min", "Measured", "Max", "Result"]`.
     - Writes each parameter and determines PASS / FAIL / N/A verdict.
     - Saves the file and shows success popup with `messagebox.showinfo`.

---

### Phase 8: Teardown & Transition

1. **`TestDashboardApp.on_closing()`**
   - Calls **`self.stop_serial()`** to cleanly close COM port and terminate the reader thread.
   - Re-displays the parent window: `self.root.master.deiconify()`.
   - Destroys dashboard window: `self.root.destroy()`.

---

## 3. Function & Method Reference Table

| Module | Class / Scope | Function / Method | Trigger / Caller | Description |
| :--- | :--- | :--- | :--- | :--- |
| **`main.py`** | Global | `resource_path(relative_path)` | Throughout app | Resolves absolute file path for bundled PyInstaller (`sys._MEIPASS`) or raw script runs. |
| **`main.py`** | `SplashScreen` | `__init__(root, on_close)` | Application startup | Hides root, shows borderless splash window with logo and centers it. |
| **`main.py`** | `SplashScreen` | `close_splash()` | Splash 3s timer expired | Destroys splash window and executes callback to launch main app. |
| **`main.py`** | Global | `launch_main_application(root)` | `close_splash()` | Initializes `SelectionWindow` and reveals root window. |
| **`selection_window.py`** | `SelectionWindow` | `__init__(root)` | `launch_main_application()` | Loads `config.json` and prepares model selection window. |
| **`selection_window.py`** | `SelectionWindow` | `create_widgets()` | `SelectionWindow.__init__` | Constructs Listbox and Select/Cancel buttons. |
| **`selection_window.py`** | `SelectionWindow` | `open_dashboard()` | "Select" button click | Hides selection window and opens `TestDashboardApp` in a `Toplevel`. |
| **`test_dashboard.py`** | `TestDashboardApp` | `__init__(root, config, asm)` | `open_dashboard()` | Initializes queues, state, builds UI, populates tables, and starts queue polling. |
| **`test_dashboard.py`** | `TestDashboardApp` | `update_serial_ports()` | `__init__` / Port Refresh | Queries COM ports from OS and updates combobox. |
| **`test_dashboard.py`** | `TestDashboardApp` | `create_widgets()` | `__init__` | Builds 2-column layout (Control Panel, Results Table, Matcher Panel). |
| **`test_dashboard.py`** | `TestDashboardApp` | `_create_control_panel(p)` | `create_widgets()` | Builds COM controls, test buttons, corner position buttons, and observation log. |
| **`test_dashboard.py`** | `TestDashboardApp` | `_create_data_table(p)` | `create_widgets()` | Builds Treeview with parameter limits and measurement columns. |
| **`test_dashboard.py`** | `TestDashboardApp` | `_create_matcher_panel(p)` | `create_widgets()` | Builds Matcher 1 and Matcher 2 slider widgets. |
| **`test_dashboard.py`** | `TestDashboardApp` | `populate_table()` | `__init__` | Reads parameters from `config.json` and inserts initial rows in Treeview. |
| **`test_dashboard.py`** | `TestDashboardApp` | `update_table(values)` | `process_queue()` | Converts raw values to floats ($/ 1000$), evaluates thresholds, sets Pass/Fail colors. |
| **`test_dashboard.py`** | `TestDashboardApp` | `on_matcher1_change(val)` | Matcher 1 slider moved | 50ms debounced sender for `CMD:SET_M1 <val>`. |
| **`test_dashboard.py`** | `TestDashboardApp` | `on_matcher2_change(val)` | Matcher 2 slider moved | 50ms debounced sender for `CMD:SET_M2 <val>`. |
| **`test_dashboard.py`** | `TestDashboardApp` | `perform_test()` | "Perform Test" button | Sends `CMD:PERFORM_TEST` via serial. |
| **`test_dashboard.py`** | `TestDashboardApp` | `stop_test()` | "Stop Test" button | Sends `CMD:STOP_TEST` via serial. |
| **`test_dashboard.py`** | `TestDashboardApp` | `_send_command(cmd)` | Buttons & Sliders | Encodes and writes ASCII command string to open serial port. |
| **`test_dashboard.py`** | `TestDashboardApp` | `toggle_serial_connection()`| "Connect" button | Toggles serial port connection state between open and closed. |
| **`test_dashboard.py`** | `TestDashboardApp` | `start_serial()` | `toggle_serial_connection` | Opens COM port and starts `read_serial_data` worker thread. |
| **`test_dashboard.py`** | `TestDashboardApp` | `stop_serial()` | `toggle_serial_connection` | Closes COM port and stops background reader thread. |
| **`test_dashboard.py`** | `TestDashboardApp` | `read_serial_data()` | `start_serial` (Thread) | Loops on `readline()` and places lines into `gui_queue`. |
| **`test_dashboard.py`** | `TestDashboardApp` | `process_queue()` | `root.after(100, ...)` | Drains queue, logs to observation window, and dispatches to `update_table`. |
| **`test_dashboard.py`** | `TestDashboardApp` | `flash_firmware()` | "Flash Firmware" button | Runs `STM32_Programmer_CLI.exe` in background thread, logs output, auto-reconnects COM. |
| **`test_dashboard.py`** | `TestDashboardApp` | `export_report()` | "Export Test Report" button| Exports Treeview test results and Pass/Fail status to an Excel `.xlsx` file. |
| **`test_dashboard.py`** | `TestDashboardApp` | `log_to_monitor(msg)` | Logging calls | Safely appends messages to disabled Observation ScrolledText widget. |
| **`test_dashboard.py`** | `TestDashboardApp` | `on_closing()` | Window 'X' or Change Model | Closes serial connection, destroys dashboard, and unhides Selection Window. |
| **`gui_flasher.py`** | Standalone | `load_config()`, `flash_firmware()`, `App` | Standalone Execution | Standalone GUI for firmware flashing only. |
| **`test_station.py`** | Standalone | `load_config()`, `present_choices()`, `flash_firmware()` | CLI Execution | Standalone command-line utility for firmware flashing. |

---

## 4. Hardware Interfaces & Data Formats

### 1. Serial Port UART Interface
- **Baud Rate**: 115200, 8 Data Bits, 1 Stop Bit, No Parity.
- **Commands Sent**:
  - `CMD:PERFORM_TEST\n`
  - `CMD:STOP_TEST\n`
  - `CMD:CONFIG1\n`, `CMD:CONFIG2\n`, `CMD:CONFIG3\n`, `CMD:CONFIG4\n`
  - `CMD:SET_M1 <0-100>\n`, `CMD:SET_M2 <0-100>\n`
- **Data Packet Received**:
  - `DATA,<val1>,<val2>,<val3>,...\n`
  - Scaling formula: $\text{Value} = \frac{\text{raw}}{1000.0}$
  - Parameter mapping is sequential based on the parameter list order in `config.json`.

### 2. Programmer Interface
- **Binary**: `STM32_Programmer_CLI.exe`
- **Arguments**: `-c port=SWD -d "<firmware_path>" -v -hardRst -s`
- **Protocol**: ST-Link SWD (Serial Wire Debug).
