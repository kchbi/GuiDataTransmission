import os
import sys
import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox, filedialog
import serial
import serial.tools.list_ports
import subprocess
import threading
import queue
import shlex
from datetime import datetime

from gui_flasher import resource_path

# Excel dependency
try:
    from openpyxl import Workbook
    from openpyxl.worksheet.worksheet import Worksheet
    from openpyxl.styles import Font
except ImportError:
    print("ERROR: openpyxl not installed. Run: python -m pip install openpyxl")
    sys.exit(1)


class TestDashboardApp:
    def __init__(self, root, config, assembly_name):
        self.root = root
        self.config = config
        self.assembly_name = assembly_name

        # Matcher state
        self.matcher1_var = tk.IntVar(value=0)
        self.matcher2_var = tk.IntVar(value=0)
        self._m1_after = None
        self._m2_after = None

        if self.assembly_name not in self.config.get('assemblies', {}):
            messagebox.showerror("Config Error",
                                 f"Assembly '{self.assembly_name}' not found.")
            self.root.destroy()
            return

        self.assembly_config = self.config['assemblies'][self.assembly_name]

        self.root.title(f"Match Network Analyzer - {self.assembly_name}")
        self.root.geometry("1020x720")

        self.serial_port = None
        self.is_running = False
        self.gui_queue = queue.Queue()
        self.item_map = {}

        self.create_widgets()
        self.populate_table()
        self.update_serial_ports()

        self.root.after(100, self.process_queue)
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    # --------------------------------------------------
    # UI
    # --------------------------------------------------
    def update_serial_ports(self):
        try:
            ports = [p.device for p in serial.tools.list_ports.comports()]
            self.port_combo["values"] = ports
            if ports:
                self.port_combo.current(0)
        except Exception as e:
            self.log_to_monitor(f"ERROR listing COM ports: {e}\n")

    def create_widgets(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill="both", expand=True)

        # 40% Controls | 60% Test Results
        main.columnconfigure(0, weight=4, minsize=260)
        main.columnconfigure(1, weight=6)
        main.rowconfigure(0, weight=1)
        main.rowconfigure(1, weight=0)

        self._create_control_panel(main).grid(
            row=0, column=0, sticky="nswe", padx=(0, 10)
        )
        self._create_data_table(main).grid(
            row=0, column=1, sticky="nswe"
        )
        self._create_matcher_panel(main).grid(
            row=1, column=1, sticky="we", pady=(10, 0)
        )

        style = ttk.Style()
        style.configure("Treeview", rowheight=18, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        style.map("Treeview", background=[('selected', '#347083')])
        self.data_table.tag_configure('fail', background='#FFC0CB')
        self.data_table.tag_configure('pass', background='#90EE90')

    def _create_control_panel(self, parent):
        frame = ttk.LabelFrame(parent, text="Controls", padding=10)
        frame.pack_propagate(False)

        conn = ttk.Frame(frame)
        conn.pack(fill="x", pady=5)

        ttk.Label(conn, text="Port:").pack(side="left")
        self.port_var = tk.StringVar()
        self.port_combo = ttk.Combobox(
            conn, textvariable=self.port_var,
            state="readonly", width=15
        )
        self.port_combo.pack(side="left", fill="x", expand=True, padx=5)

        self.connect_button = ttk.Button(
            conn, text="Connect",
            command=self.toggle_serial_connection
        )
        self.connect_button.pack(side="left")

        ttk.Separator(frame).pack(fill="x", pady=10)

        ttk.Button(frame, text="Change Matching Network",
                   command=self.on_closing).pack(fill="x", pady=5)
        ttk.Button(frame, text="Perform Test",
                   command=self.perform_test).pack(fill="x", pady=5)
        ttk.Button(frame, text="Stop Test",
                   command=self.stop_test).pack(fill="x", pady=5)

        motor = ttk.LabelFrame(frame, text="Corner Positions", padding=10)
        motor.pack(fill="x", pady=10)
        motor.columnconfigure(0, weight=1)
        motor.columnconfigure(1, weight=1)

        for i in range(1, 5):
            ttk.Button(
                motor, text=f"Config {i}",
                command=lambda i=i: self._send_command(f"CMD:CONFIG{i}")
            ).grid(row=(i-1)//2, column=(i-1) % 2,
                   sticky="ew", padx=5, pady=2)

        ttk.Button(frame, text=f"Flash '{self.assembly_name}'",
                   command=self.flash_firmware).pack(fill="x", pady=10)

        ttk.Button(frame, text="Export Test Report",
                   command=self.export_report).pack(fill="x", pady=5)

        ttk.Label(frame, text="Observation Window:").pack(anchor="w")
        self.log_text = scrolledtext.ScrolledText(
            frame, height=10, state='disabled'
        )
        self.log_text.pack(fill="both", expand=True)

        return frame

    def _create_matcher_panel(self, parent):
        frame = ttk.LabelFrame(parent, text="Matcher Position", padding=10)

        ttk.Label(frame, text="Matcher 1").grid(row=0, column=0, sticky="w")
        tk.Scale(
            frame, from_=0, to=100, resolution=1,
            orient=tk.HORIZONTAL, variable=self.matcher1_var,
            command=self.on_matcher1_change
        ).grid(row=0, column=1, sticky="ew", padx=10)

        ttk.Label(frame, text="Matcher 2").grid(row=1, column=0, sticky="w")
        tk.Scale(
            frame, from_=0, to=100, resolution=1,
            orient=tk.HORIZONTAL, variable=self.matcher2_var,
            command=self.on_matcher2_change
        ).grid(row=1, column=1, sticky="ew", padx=10)

        frame.columnconfigure(1, weight=1)
        return frame

    # --------------------------------------------------
    # MATCHERS
    # --------------------------------------------------
    def on_matcher1_change(self, value):
        if self._m1_after:
            self.root.after_cancel(self._m1_after)
        self._m1_after = self.root.after(
            50, lambda: self._send_command(f"CMD:SET_M1 {int(value)}")
        )

    def on_matcher2_change(self, value):
        if self._m2_after:
            self.root.after_cancel(self._m2_after)
        self._m2_after = self.root.after(
            50, lambda: self._send_command(f"CMD:SET_M2 {int(value)}")
        )

    # --------------------------------------------------
    # TABLE
    # --------------------------------------------------
    def _create_data_table(self, parent):
        frame = ttk.LabelFrame(parent, text="Test Results", padding=10)
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        cols = ("Test Parameter", "Min", "Measured", "Max")
        self.data_table = ttk.Treeview(frame, columns=cols, show="headings")

        for col in cols:
            self.data_table.heading(col, text=col)

        self.data_table.column("Test Parameter", anchor="w", stretch=True, width=320)
        self.data_table.column("Min", anchor="center", stretch=True, width=80)
        self.data_table.column("Measured", anchor="center", stretch=True, width=100)
        self.data_table.column("Max", anchor="center", stretch=True, width=80)

        self.data_table.grid(row=0, column=0, sticky="nsew")
        return frame

    def populate_table(self):
        for p in self.assembly_config.get('parameters', []):
            iid = self.data_table.insert(
                "", "end", values=(p['name'], p['min'], "---", p['max'])
            )
            self.item_map[p['name']] = iid

    def update_table(self, values):
        params = self.assembly_config.get('parameters', [])
        if len(values) != len(params):
            return

        for i, raw in enumerate(values):
            try:
                val = float(raw) / 1000.0
                p = params[i]
                iid = self.item_map[p['name']]
                self.data_table.set(iid, "Measured", f"{val:.3f}")
                self.data_table.item(
                    iid,
                    tags=('pass',) if float(p['min']) <= val <= float(p['max'])
                    else ('fail',)
                )
            except:
                pass

    # --------------------------------------------------
    # TEST COMMANDS
    # --------------------------------------------------
    def perform_test(self):
        self._send_command("CMD:PERFORM_TEST")

    def stop_test(self):
        self._send_command("CMD:STOP_TEST")

    # --------------------------------------------------
    # SERIAL
    # --------------------------------------------------
    def _send_command(self, cmd):
        try:
            if self.serial_port and self.serial_port.is_open:
                self.serial_port.write((cmd + '\n').encode())
        except serial.SerialException as e:
            self.log_to_monitor(f"[SERIAL WRITE ERROR] {e}\n")

    def read_serial_data(self):
        while self.is_running:
            try:
                if not self.serial_port or not self.serial_port.is_open:
                    break
                line = self.serial_port.readline().decode(errors='ignore').strip()
                if line:
                    self.gui_queue.put(line)
            except serial.SerialException as e:
                self.gui_queue.put(f"[SERIAL ERROR] {e}")
                break

    def process_queue(self):
        while not self.gui_queue.empty():
            line = self.gui_queue.get()
            self.log_to_monitor(line + "\n")
            if line.startswith("DATA,"):
                self.update_table(line.split(',')[1:])
        self.root.after(100, self.process_queue)

    def toggle_serial_connection(self):
        self.stop_serial() if self.serial_port else self.start_serial()

    def start_serial(self):
        try:
            self.serial_port = serial.Serial(self.port_var.get(), 115200, timeout=1)
            self.is_running = True
            threading.Thread(target=self.read_serial_data, daemon=True).start()
            self.connect_button.config(text="Disconnect")
        except serial.SerialException as e:
            messagebox.showerror("Serial Error", str(e))

    def stop_serial(self):
        self.is_running = False
        if self.serial_port:
            try:
                self.serial_port.close()
            except:
                pass
        self.serial_port = None
        self.connect_button.config(text="Connect")

    # --------------------------------------------------
    # EXPORT / FLASH / UTIL
    # --------------------------------------------------
    def export_report(self):
        rows = [self.data_table.item(i, "values")
                for i in self.data_table.get_children()]
        if not rows:
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not path:
            return

        wb = Workbook()
        ws = wb.active
        if ws is None:
            ws = wb.create_sheet("Test Results")
        assert isinstance(ws, Worksheet)
        ws.append(["Test Parameter", "Min", "Measured", "Max", "Result"])
        for c in ws[1]:
            c.font = Font(bold=True)

        for p, mn, m, mx in rows:
            try:
                res = "PASS" if float(mn) <= float(m) <= float(mx) else "FAIL"
            except:
                res = "N/A"
            ws.append([p, mn, m, mx, res])

        wb.save(path)
        messagebox.showinfo("Export Successful", path)

    def flash_firmware(self):
        firmware = resource_path(self.assembly_config['firmwareFile'])
        cmd = self.assembly_config['flashCommand'].replace(
            "{firmware_path}", f'"{firmware}"'
        )
        # Remember the port before disconnecting
        saved_port = self.port_var.get()

        def log(message):
            self.root.after(0, lambda m=message: self.log_to_monitor(m + "\n"))

        def reconnect_serial(retries=5):
            import time
            for attempt in range(1, retries + 1):
                log(f"Reconnect attempt {attempt}/{retries}...")
                time.sleep(2)
                try:
                    self.serial_port = serial.Serial(saved_port, 115200, timeout=1)
                    self.is_running = True
                    threading.Thread(target=self.read_serial_data, daemon=True).start()
                    self.root.after(0, lambda: self.connect_button.config(text="Disconnect"))
                    log(f"Reconnected on {saved_port} successfully!")
                    return
                except serial.SerialException as e:
                    log(f"Attempt {attempt} failed: {e}")
            log("ERROR: Could not reconnect after flashing. Please reconnect manually.")

        def run():
            log("---------------------------------------------------")
            log(f"Flashing '{self.assembly_name}'...")
            log(f"Firmware: {self.assembly_config['firmwareFile']}")
            log(f"Executing: {cmd}")
            log("---------------------------------------------------")

            # Stop serial before flashing
            self.is_running = False
            if self.serial_port:
                try:
                    self.serial_port.close()
                except:
                    pass
                self.serial_port = None
            self.root.after(0, lambda: self.connect_button.config(text="Connect"))

            import time
            time.sleep(1)

            log("Flashing in progress... please wait.")

            result = subprocess.run(
                cmd,
                shell=True,
                capture_output=True,
                text=True,
                encoding="latin-1"
            )

            if result.stdout:
                log("\n--- Programmer Output ---")
                log(result.stdout)
            if result.stderr:
                log("\n--- Programmer Errors ---")
                log(result.stderr)

            if result.returncode == 0:
                log("\n--- SUCCESS ---")
                log("Firmware flashed successfully.")
                log(f"Waiting for {saved_port} to come back...")
                reconnect_serial()
            else:
                log("\n--- FAILURE ---")
                log(f"An error occurred (return code: {result.returncode}).")

        threading.Thread(target=run, daemon=True).start()

    def log_to_monitor(self, msg):
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, msg)
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')

    def on_closing(self):
        self.stop_serial()
        self.root.master.deiconify()
        self.root.destroy()
