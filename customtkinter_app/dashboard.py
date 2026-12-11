import os
import sys
import json
import time
import queue
import threading
import subprocess
from datetime import datetime

import serial
import serial.tools.list_ports
from PIL import Image

import customtkinter as ctk
from tkinter import filedialog, messagebox

# Excel dependency
try:
    from openpyxl import Workbook
    from openpyxl.worksheet.worksheet import Worksheet
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("ERROR: openpyxl not installed. Please run: pip install openpyxl")
    sys.exit(1)


# ---------------------------------------------------------------------------
# Path Helper
# ---------------------------------------------------------------------------
def resource_path(relative_path):
    """Get absolute path to resource, referencing shared workspace root or PyInstaller bundle."""
    meipass = getattr(sys, '_MEIPASS', None)
    if meipass is not None:
        return os.path.join(meipass, relative_path)

    # Check shared workspace root first (single source of truth)
    root_candidate = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", relative_path))
    if os.path.exists(root_candidate):
        return root_candidate

    # Fallback to local subfolder if present
    local_candidate = os.path.abspath(os.path.join(os.path.dirname(__file__), relative_path))
    if os.path.exists(local_candidate):
        return local_candidate

    return root_candidate


# ---------------------------------------------------------------------------
# Searchable Assembly Selector Dialog
# ---------------------------------------------------------------------------
class SearchableAssemblyDialog(ctk.CTkToplevel):
    def __init__(self, parent, assemblies, current_assembly, on_select, config=None):
        super().__init__(parent)

        self.assemblies = assemblies
        self.current_assembly = current_assembly
        self.on_select = on_select
        self.app_config = config or {}
        self.rendered_items = []

        # Window settings
        self.title("Select Assembly Profile")
        self.attributes("-topmost", True)
        self.transient(parent)

        w, h = 440, 520
        # Center over parent
        parent.update_idletasks()
        px = parent.winfo_rootx()
        py = parent.winfo_rooty()
        pw = parent.winfo_width()
        ph = parent.winfo_height()
        x = px + max((pw - w) // 2, 20)
        y = py + max((ph - h) // 2, 20)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(360, 400)

        # Outer card container
        self.card = ctk.CTkFrame(
            self,
            corner_radius=14,
            fg_color=("#ffffff", "#1e293b"),
            border_width=2,
            border_color=("#e2e8f0", "#334155")
        )
        self.card.pack(fill="both", expand=True, padx=4, pady=4)
        self.card.grid_columnconfigure(0, weight=1)
        self.card.grid_rowconfigure(2, weight=1)

        # Header Title & Count
        header_frame = ctk.CTkFrame(self.card, fg_color="transparent")
        header_frame.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 6))

        ctk.CTkLabel(
            header_frame,
            text="Assembly Selection",
            font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold")
        ).pack(side="left")

        self.count_badge = ctk.CTkLabel(
            header_frame,
            text=f"{len(self.assemblies)} total",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            fg_color=("#e2e8f0", "#334155"),
            text_color=("#475569", "#cbd5e1"),
            corner_radius=6,
            padx=8,
            pady=2
        )
        self.count_badge.pack(side="right")

        # Search Bar Frame
        search_frame = ctk.CTkFrame(self.card, fg_color="transparent")
        search_frame.grid(row=1, column=0, sticky="ew", padx=16, pady=(4, 10))
        search_frame.grid_columnconfigure(0, weight=1)

        self.search_entry = ctk.CTkEntry(
            search_frame,
            placeholder_text="🔍 Type part number or name...",
            height=38,
            font=ctk.CTkFont(family="Segoe UI", size=13),
            corner_radius=8
        )
        self.search_entry.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.search_entry.bind("<KeyRelease>", self.on_search_key)
        self.search_entry.bind("<Return>", self.on_return_pressed)

        clear_btn = ctk.CTkButton(
            search_frame,
            text="✕",
            width=36,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color=("#e2e8f0", "#334155"),
            hover_color=("#cbd5e1", "#475569"),
            text_color=("#475569", "#f8fafc"),
            corner_radius=8,
            command=self.clear_search
        )
        clear_btn.grid(row=0, column=1)

        # Scrollable list of assemblies
        self.scroll_frame = ctk.CTkScrollableFrame(self.card, fg_color="transparent")
        self.scroll_frame.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 12))

        # Render list
        self.render_list()

        # Keyboard shortcuts
        self.bind("<Escape>", lambda e: self.destroy())

        # Auto-focus the search bar
        self.after(60, lambda: self.search_entry.focus_set())

    def clear_search(self):
        self.search_entry.delete(0, "end")
        self.render_list()
        self.search_entry.focus_set()

    def on_search_key(self, event=None):
        self.render_list(self.search_entry.get())

    def on_return_pressed(self, event=None):
        if self.rendered_items:
            self.select_assembly(self.rendered_items[0])

    def render_list(self, query=""):
        for widget in self.scroll_frame.winfo_children():
            widget.destroy()

        clean_query = query.strip().lower()
        matched = [a for a in self.assemblies if clean_query in a.lower()]
        self.rendered_items = matched

        if clean_query:
            self.count_badge.configure(text=f"{len(matched)} of {len(self.assemblies)}")
        else:
            self.count_badge.configure(text=f"{len(self.assemblies)} total")

        if not matched:
            no_match = ctk.CTkLabel(
                self.scroll_frame,
                text=f"No assemblies matching '{query}'",
                font=ctk.CTkFont(family="Segoe UI", size=13),
                text_color="#94a3b8"
            )
            no_match.pack(pady=40)
            return

        for asm_name in matched:
            is_active = (asm_name == self.current_assembly)
            params = self.app_config.get("assemblies", {}).get(asm_name, {}).get("parameters", [])
            param_count = len(params)

            item_btn = ctk.CTkButton(
                self.scroll_frame,
                text=f"{'✓  ' if is_active else '    '}{asm_name}  ({param_count} params)",
                anchor="w",
                height=38,
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold" if is_active else "normal"),
                fg_color="#2563eb" if is_active else ("#f8fafc", "#0f172a"),
                text_color="#ffffff" if is_active else ("#0f172a", "#f8fafc"),
                hover_color="#1d4ed8" if is_active else ("#e2e8f0", "#334155"),
                corner_radius=8,
                command=lambda chosen=asm_name: self.select_assembly(chosen)
            )
            item_btn.pack(fill="x", pady=3)

    def select_assembly(self, chosen):
        self.destroy()
        if self.on_select:
            self.on_select(chosen)


# ---------------------------------------------------------------------------
# Modern CustomTkinter Match Network Dashboard
# ---------------------------------------------------------------------------
class ModernMatchNetworkDashboard(ctk.CTk):
    def __init__(self, config_path=None):
        super().__init__()

        # Window Setup
        self.title("AssemblyCheck Pro - Orbit & Skyline")
        self.geometry("1200x820")
        self.minsize(1080, 720)

        # Set appearance mode and color theme
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        # Set Window Icon
        try:
            ico_path = resource_path("logo.ico")
            if os.path.exists(ico_path):
                self.iconbitmap(ico_path)
        except Exception:
            pass

        # Load Configuration
        self.config_path = config_path or resource_path("config.json")
        self.app_config = self.load_config()
        self.assemblies = list(self.app_config.get("assemblies", {}).keys())

        if not self.assemblies:
            messagebox.showerror("Configuration Error", "No assemblies found in config.json!")
            self.destroy()
            return

        self.current_assembly_name = self.assemblies[0]
        self.assembly_config = self.app_config["assemblies"][self.current_assembly_name]

        # Serial & Threading State
        self.serial_port = None
        self.is_running = False
        self.gui_queue = queue.Queue()

        # Matcher slider debounce timer handles
        self._m1_debounce_job = None
        self._m2_debounce_job = None

        # Table Row Widget Map: {param_name: {"measured_lbl": ..., "status_lbl": ..., "min": ..., "max": ...}}
        self.param_rows = {}

        # Build Complete UI
        self.create_layout()

        # Populate Initial Data
        self.populate_parameters_table()
        self.refresh_serial_ports()

        # Start Queue Poller
        self.after(100, self.process_queue)

        # Protocol for clean shutdown
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

    # -----------------------------------------------------------------------
    # Config Loader
    # -----------------------------------------------------------------------
    def load_config(self):
        try:
            with open(self.config_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            messagebox.showerror("Config Error", f"Failed to load config.json: {e}")
            return {"assemblies": {}}

    # -----------------------------------------------------------------------
    # Main UI Layout
    # -----------------------------------------------------------------------
    def create_layout(self):
        # Configure root grid
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=0)  # Left Sidebar
        self.grid_columnconfigure(1, weight=1)  # Right Content

        # 1. Top Header Bar
        self.create_header()

        # 2. Left Control Sidebar
        self.create_sidebar()

        # 3. Right Main Content Area
        self.create_main_content()

    # -----------------------------------------------------------------------
    # Header Bar
    # -----------------------------------------------------------------------
    def create_header(self):
        header_frame = ctk.CTkFrame(self, height=65, corner_radius=0, fg_color=("#1e293b", "#0f172a"))
        header_frame.grid(row=0, column=0, columnspan=2, sticky="ew", padx=0, pady=0)
        header_frame.grid_columnconfigure(1, weight=1)

        # Logo & App Title
        left_header = ctk.CTkFrame(header_frame, fg_color="transparent")
        left_header.grid(row=0, column=0, padx=16, pady=10, sticky="w")

        # Load adaptive transparent logo
        try:
            dark_logo = resource_path("logo_dark.png")
            light_logo = resource_path("logo_light.png")
            if os.path.exists(dark_logo) and os.path.exists(light_logo):
                img_dark = Image.open(dark_logo)
                img_light = Image.open(light_logo)
                ctk_img = ctk.CTkImage(light_image=img_light, dark_image=img_dark, size=(108, 46))
                logo_lbl = ctk.CTkLabel(left_header, image=ctk_img, text="")
                logo_lbl.pack(side="left", padx=(0, 14))
            elif os.path.exists(resource_path("OrbitandSkyline.jpg")):
                img = Image.open(resource_path("OrbitandSkyline.jpg"))
                ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=(108, 46))
                logo_lbl = ctk.CTkLabel(left_header, image=ctk_img, text="")
                logo_lbl.pack(side="left", padx=(0, 14))
        except Exception:
            pass

        title_container = ctk.CTkFrame(left_header, fg_color="transparent")
        title_container.pack(side="left")
        app_title = ctk.CTkLabel(title_container, text="ASSEMBLYCHECK PRO", font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"))
        app_title.pack(anchor="w")
        subtitle = ctk.CTkLabel(title_container, text="Next-Gen Semiconductor Testing & Calibration Platform", font=ctk.CTkFont(family="Segoe UI", size=11), text_color="#94a3b8")
        subtitle.pack(anchor="w")

        # Right Header: Assembly Picker, Status Pill & Theme Switcher
        right_header = ctk.CTkFrame(header_frame, fg_color="transparent")
        right_header.grid(row=0, column=2, padx=16, pady=10, sticky="e")

        # Searchable Assembly Selector Button
        ctk.CTkLabel(right_header, text="Assembly:", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color="#cbd5e1").pack(side="left", padx=(0, 6))
        self.assembly_btn = ctk.CTkButton(
            right_header,
            text=f"{self.current_assembly_name}  🔍 ▾",
            command=self.open_assembly_selector,
            width=240,
            height=32,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color="#2563eb",
            hover_color="#1d4ed8",
            corner_radius=8
        )
        self.assembly_btn.pack(side="left", padx=(0, 14))

        # Hardware Status Pill
        self.status_pill = ctk.CTkLabel(
            right_header,
            text="● Disconnected",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color="#ef4444",
            text_color="#ffffff",
            corner_radius=12,
            width=130,
            height=28
        )
        self.status_pill.pack(side="left", padx=(0, 12))

        # Theme Switcher
        self.theme_menu = ctk.CTkOptionMenu(
            right_header,
            values=["Dark", "Light", "System"],
            command=ctk.set_appearance_mode,
            width=90,
            height=28,
            corner_radius=8,
            fg_color="#334155",
            button_color="#475569"
        )
        self.theme_menu.set("Dark")
        self.theme_menu.pack(side="left")

    # -----------------------------------------------------------------------
    # Left Sidebar (Controls & Actions)
    # -----------------------------------------------------------------------
    def create_sidebar(self):
        sidebar = ctk.CTkScrollableFrame(self, width=320, corner_radius=0, fg_color=("#f1f5f9", "#0f172a"))
        sidebar.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        sidebar.grid_columnconfigure(0, weight=1)

        # CARD 1: Hardware Connection
        conn_card = ctk.CTkFrame(sidebar, corner_radius=10, fg_color=("#ffffff", "#1e293b"), border_width=1, border_color=("#e2e8f0", "#334155"))
        conn_card.pack(fill="x", padx=10, pady=(10, 8))

        ctk.CTkLabel(conn_card, text="Serial Connection", font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold")).pack(anchor="w", padx=12, pady=(10, 6))

        port_select_frame = ctk.CTkFrame(conn_card, fg_color="transparent")
        port_select_frame.pack(fill="x", padx=12, pady=4)
        port_select_frame.grid_columnconfigure(0, weight=1)

        self.port_combo = ctk.CTkComboBox(port_select_frame, values=[], state="readonly", height=32, corner_radius=6)
        self.port_combo.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        refresh_btn = ctk.CTkButton(
            port_select_frame, text="⟳", width=36, height=32,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self.refresh_serial_ports, corner_radius=6,
            fg_color="#475569", hover_color="#334155"
        )
        refresh_btn.grid(row=0, column=1)

        self.connect_btn = ctk.CTkButton(
            conn_card, text="Connect Hardware", height=34,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.toggle_serial_connection,
            fg_color="#10b981", hover_color="#059669", corner_radius=8
        )
        self.connect_btn.pack(fill="x", padx=12, pady=(8, 12))

        # CARD 2: Test Execution
        test_card = ctk.CTkFrame(sidebar, corner_radius=10, fg_color=("#ffffff", "#1e293b"), border_width=1, border_color=("#e2e8f0", "#334155"))
        test_card.pack(fill="x", padx=10, pady=8)

        ctk.CTkLabel(test_card, text="Test Sequence", font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold")).pack(anchor="w", padx=12, pady=(10, 6))

        test_btn_grid = ctk.CTkFrame(test_card, fg_color="transparent")
        test_btn_grid.pack(fill="x", padx=12, pady=(0, 8))
        test_btn_grid.grid_columnconfigure(0, weight=1)
        test_btn_grid.grid_columnconfigure(1, weight=1)

        self.start_test_btn = ctk.CTkButton(
            test_btn_grid, text="▶ Run Test", height=36,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.perform_test,
            fg_color="#2563eb", hover_color="#1d4ed8", corner_radius=8
        )
        self.start_test_btn.grid(row=0, column=0, padx=(0, 4), sticky="ew")

        self.stop_test_btn = ctk.CTkButton(
            test_btn_grid, text="⏹ Stop", height=36,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.stop_test,
            fg_color="#dc2626", hover_color="#b91c1c", corner_radius=8
        )
        self.stop_test_btn.grid(row=0, column=1, padx=(4, 0), sticky="ew")

        # CARD 3: Corner Positions
        corner_card = ctk.CTkFrame(sidebar, corner_radius=10, fg_color=("#ffffff", "#1e293b"), border_width=1, border_color=("#e2e8f0", "#334155"))
        corner_card.pack(fill="x", padx=10, pady=8)

        ctk.CTkLabel(corner_card, text="Configurations", font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold")).pack(anchor="w", padx=12, pady=(10, 6))

        corner_grid = ctk.CTkFrame(corner_card, fg_color="transparent")
        corner_grid.pack(fill="x", padx=12, pady=(0, 10))
        corner_grid.grid_columnconfigure(0, weight=1)
        corner_grid.grid_columnconfigure(1, weight=1)

        for i in range(1, 5):
            r = (i - 1) // 2
            c = (i - 1) % 2
            btn = ctk.CTkButton(
                corner_grid, text=f"Config {i}", height=32,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                fg_color="#334155", hover_color="#475569", corner_radius=6,
                command=lambda idx=i: self._send_command(f"CMD:CONFIG{idx}")
            )
            btn.grid(row=r, column=c, padx=3, pady=3, sticky="ew")

        # CARD 4: Firmware Operations & Export
        action_card = ctk.CTkFrame(sidebar, corner_radius=10, fg_color=("#ffffff", "#1e293b"), border_width=1, border_color=("#e2e8f0", "#334155"))
        action_card.pack(fill="x", padx=10, pady=8)

        ctk.CTkLabel(action_card, text="Firmware & Reports", font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold")).pack(anchor="w", padx=12, pady=(10, 6))

        self.flash_btn = ctk.CTkButton(
            action_card, text="⚡ Flash Firmware (SWD)", height=34,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.flash_firmware,
            fg_color="#8b5cf6", hover_color="#7c3aed", corner_radius=8
        )
        self.flash_btn.pack(fill="x", padx=12, pady=4)

        self.export_btn = ctk.CTkButton(
            action_card, text="📊 Export Excel Report", height=34,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.export_report,
            fg_color="#0284c7", hover_color="#0369a1", corner_radius=8
        )
        self.export_btn.pack(fill="x", padx=12, pady=(4, 12))

    # -----------------------------------------------------------------------
    # Right Main Content (Telemetry Table, Matcher Sliders, Console)
    # -----------------------------------------------------------------------
    def create_main_content(self):
        main_content = ctk.CTkFrame(self, fg_color="transparent")
        main_content.grid(row=1, column=1, sticky="nsew", padx=14, pady=10)

        main_content.grid_rowconfigure(0, weight=6)  # Telemetry Table
        main_content.grid_rowconfigure(1, weight=2)  # Matcher Sliders
        main_content.grid_rowconfigure(2, weight=3)  # Observation Log
        main_content.grid_columnconfigure(0, weight=1)

        # 1. Telemetry / Parameter Results Card
        self.table_card = ctk.CTkFrame(main_content, corner_radius=10, fg_color=("#ffffff", "#1e293b"), border_width=1, border_color=("#e2e8f0", "#334155"))
        self.table_card.grid(row=0, column=0, sticky="nsew", pady=(0, 8))
        self.table_card.grid_rowconfigure(1, weight=1)
        self.table_card.grid_columnconfigure(0, weight=1)

        # Table Header Banner
        tbl_header_frame = ctk.CTkFrame(self.table_card, fg_color="transparent")
        tbl_header_frame.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 6))

        ctk.CTkLabel(tbl_header_frame, text="Parametric Test Results", font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold")).pack(side="left")

        self.results_summary_lbl = ctk.CTkLabel(
            tbl_header_frame, text="Ready for Test",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color="#334155", corner_radius=6, padx=10, pady=2
        )
        self.results_summary_lbl.pack(side="right")

        # Scrollable Parameters List
        self.table_scroll_frame = ctk.CTkScrollableFrame(self.table_card, fg_color="transparent")
        self.table_scroll_frame.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))
        self.table_scroll_frame.grid_columnconfigure(0, weight=4)  # Parameter Name
        self.table_scroll_frame.grid_columnconfigure(1, weight=2)  # Min
        self.table_scroll_frame.grid_columnconfigure(2, weight=2)  # Measured
        self.table_scroll_frame.grid_columnconfigure(3, weight=2)  # Max
        self.table_scroll_frame.grid_columnconfigure(4, weight=2)  # Status

        # 2. Matcher Tuning Sliders Card
        matcher_card = ctk.CTkFrame(main_content, corner_radius=10, fg_color=("#ffffff", "#1e293b"), border_width=1, border_color=("#e2e8f0", "#334155"))
        matcher_card.grid(row=1, column=0, sticky="nsew", pady=(0, 8))
        matcher_card.grid_columnconfigure(1, weight=1)

        # Matcher 1
        ctk.CTkLabel(matcher_card, text="Matcher 1 Position", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold")).grid(row=0, column=0, padx=16, pady=(12, 4), sticky="w")
        self.m1_slider = ctk.CTkSlider(matcher_card, from_=0, to=100, number_of_steps=100, command=self.on_matcher1_change, height=18)
        self.m1_slider.set(0)
        self.m1_slider.grid(row=0, column=1, padx=12, pady=(12, 4), sticky="ew")
        self.m1_val_lbl = ctk.CTkLabel(matcher_card, text="0 %", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), width=50)
        self.m1_val_lbl.grid(row=0, column=2, padx=(0, 16), pady=(12, 4))

        # Matcher 2
        ctk.CTkLabel(matcher_card, text="Matcher 2 Position", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold")).grid(row=1, column=0, padx=16, pady=(4, 12), sticky="w")
        self.m2_slider = ctk.CTkSlider(matcher_card, from_=0, to=100, number_of_steps=100, command=self.on_matcher2_change, height=18)
        self.m2_slider.set(0)
        self.m2_slider.grid(row=1, column=1, padx=12, pady=(4, 12), sticky="ew")
        self.m2_val_lbl = ctk.CTkLabel(matcher_card, text="0 %", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), width=50)
        self.m2_val_lbl.grid(row=1, column=2, padx=(0, 16), pady=(4, 12))

        # 3. Observation Console Card
        console_card = ctk.CTkFrame(main_content, corner_radius=10, fg_color=("#ffffff", "#1e293b"), border_width=1, border_color=("#e2e8f0", "#334155"))
        console_card.grid(row=2, column=0, sticky="nsew")
        console_card.grid_rowconfigure(1, weight=1)
        console_card.grid_columnconfigure(0, weight=1)

        console_header = ctk.CTkFrame(console_card, fg_color="transparent")
        console_header.grid(row=0, column=0, sticky="ew", padx=16, pady=(8, 4))

        ctk.CTkLabel(console_header, text="Hardware Observation Console", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold")).pack(side="left")

        clear_btn = ctk.CTkButton(
            console_header, text="Clear Log", width=70, height=24,
            font=ctk.CTkFont(family="Segoe UI", size=11),
            fg_color="#475569", hover_color="#334155", corner_radius=6,
            command=self.clear_console
        )
        clear_btn.pack(side="right")

        self.console_textbox = ctk.CTkTextbox(
            console_card, font=ctk.CTkFont(family="Consolas", size=11),
            corner_radius=6, fg_color=("#f8fafc", "#0b0f19"),
            text_color=("#0f172a", "#38bdf8")  # type: ignore
        )
        self.console_textbox.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))

    # -----------------------------------------------------------------------
    # Table Population & Real-Time Formatting
    # -----------------------------------------------------------------------
    def populate_parameters_table(self):
        # Clear existing rows
        for widget in self.table_scroll_frame.winfo_children():
            widget.destroy()
        self.param_rows.clear()

        # Add Column Headers
        headers = ["Test Parameter", "Min Limit", "Measured", "Max Limit", "Verdict"]
        for col_idx, h_text in enumerate(headers):
            h_lbl = ctk.CTkLabel(
                self.table_scroll_frame, text=h_text,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color="#94a3b8", anchor="center" if col_idx > 0 else "w"
            )
            h_lbl.grid(row=0, column=col_idx, padx=6, pady=(4, 8), sticky="ew" if col_idx > 0 else "w")

        # Separator line
        sep = ctk.CTkFrame(self.table_scroll_frame, height=1, fg_color="#334155")
        sep.grid(row=1, column=0, columnspan=5, sticky="ew", pady=(0, 6))

        parameters = self.assembly_config.get("parameters", [])
        for row_idx, p in enumerate(parameters, start=2):
            p_name = p["name"]
            p_min = p["min"]
            p_max = p["max"]

            # Alternate row background
            bg_color = "transparent"

            row_container = ctk.CTkFrame(self.table_scroll_frame, fg_color=bg_color, corner_radius=4)
            row_container.grid(row=row_idx, column=0, columnspan=5, sticky="ew", pady=2)
            row_container.grid_columnconfigure(0, weight=4)
            row_container.grid_columnconfigure(1, weight=2)
            row_container.grid_columnconfigure(2, weight=2)
            row_container.grid_columnconfigure(3, weight=2)
            row_container.grid_columnconfigure(4, weight=2)

            name_lbl = ctk.CTkLabel(row_container, text=p_name, font=ctk.CTkFont(family="Segoe UI", size=12), anchor="w")
            name_lbl.grid(row=0, column=0, padx=8, pady=4, sticky="w")

            min_lbl = ctk.CTkLabel(row_container, text=f"{float(p_min):.3f}", font=ctk.CTkFont(family="Consolas", size=11), text_color="#94a3b8")
            min_lbl.grid(row=0, column=1, padx=4, pady=4)

            meas_lbl = ctk.CTkLabel(row_container, text="---", font=ctk.CTkFont(family="Consolas", size=12, weight="bold"), text_color="#f8fafc")
            meas_lbl.grid(row=0, column=2, padx=4, pady=4)

            max_lbl = ctk.CTkLabel(row_container, text=f"{float(p_max):.3f}", font=ctk.CTkFont(family="Consolas", size=11), text_color="#94a3b8")
            max_lbl.grid(row=0, column=3, padx=4, pady=4)

            status_lbl = ctk.CTkLabel(
                row_container, text="PENDING", font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
                fg_color="#475569", text_color="#ffffff", corner_radius=6, width=65, height=22
            )
            status_lbl.grid(row=0, column=4, padx=6, pady=4)

            self.param_rows[p_name] = {
                "measured_lbl": meas_lbl,
                "status_lbl": status_lbl,
                "min": float(p_min),
                "max": float(p_max)
            }

        self.results_summary_lbl.configure(text=f"{len(parameters)} Parameters Ready", fg_color="#334155", text_color="#ffffff")

    def update_table_telemetry(self, values):
        parameters = self.assembly_config.get("parameters", [])
        if len(values) != len(parameters):
            self.log_to_console(f"[WARN] Telemetry count ({len(values)}) does not match parameter count ({len(parameters)})")
            return

        pass_count = 0
        total_count = len(parameters)

        for i, raw in enumerate(values):
            try:
                val = float(raw) / 1000.0
                p = parameters[i]
                p_name = p["name"]
                row_data = self.param_rows.get(p_name)
                if not row_data:
                    continue

                row_data["measured_lbl"].configure(text=f"{val:.3f}")
                is_pass = (row_data["min"] <= val <= row_data["max"])

                if is_pass:
                    pass_count += 1
                    row_data["status_lbl"].configure(text="PASS", fg_color="#10b981")
                else:
                    row_data["status_lbl"].configure(text="FAIL", fg_color="#ef4444")
            except Exception as e:
                pass

        if pass_count == total_count:
            self.results_summary_lbl.configure(text=f"ALL PASS ({pass_count}/{total_count})", fg_color="#10b981", text_color="#ffffff")
        else:
            self.results_summary_lbl.configure(text=f"{pass_count}/{total_count} PASSED", fg_color="#ef4444", text_color="#ffffff")

    # -----------------------------------------------------------------------
    # Assembly Switcher & Searchable Dialog
    # -----------------------------------------------------------------------
    def open_assembly_selector(self):
        SearchableAssemblyDialog(
            parent=self,
            assemblies=self.assemblies,
            current_assembly=self.current_assembly_name,
            on_select=self.on_assembly_changed,
            config=self.app_config
        )

    def on_assembly_changed(self, new_assembly):
        self.current_assembly_name = new_assembly
        self.assembly_btn.configure(text=f"{new_assembly}  🔍 ▾")
        self.assembly_config = self.app_config["assemblies"][new_assembly]
        self.log_to_console(f"Switched assembly profile to: {new_assembly}")
        self.populate_parameters_table()

    # -----------------------------------------------------------------------
    # Matcher Sliders with 50ms Debouncing
    # -----------------------------------------------------------------------
    def on_matcher1_change(self, value):
        val_int = int(round(value))
        self.m1_val_lbl.configure(text=f"{val_int} %")
        if self._m1_debounce_job:
            self.after_cancel(self._m1_debounce_job)
        self._m1_debounce_job = self.after(50, lambda: self._send_command(f"CMD:SET_M1 {val_int}"))

    def on_matcher2_change(self, value):
        val_int = int(round(value))
        self.m2_val_lbl.configure(text=f"{val_int} %")
        if self._m2_debounce_job:
            self.after_cancel(self._m2_debounce_job)
        self._m2_debounce_job = self.after(50, lambda: self._send_command(f"CMD:SET_M2 {val_int}"))

    # -----------------------------------------------------------------------
    # Test Commands
    # -----------------------------------------------------------------------
    def perform_test(self):
        self.log_to_console("Initiating automated test sequence...")
        self._send_command("CMD:PERFORM_TEST")

    def stop_test(self):
        self.log_to_console("Stopping test sequence...")
        self._send_command("CMD:STOP_TEST")

    # -----------------------------------------------------------------------
    # Serial Port Management
    # -----------------------------------------------------------------------
    def refresh_serial_ports(self):
        try:
            ports = [p.device for p in serial.tools.list_ports.comports()]
            self.port_combo.configure(values=ports)
            if ports:
                self.port_combo.set(ports[0])
            else:
                self.port_combo.set("No Ports Found")
        except Exception as e:
            self.log_to_console(f"[SERIAL ERROR] Enumerating COM ports: {e}")

    def toggle_serial_connection(self):
        if self.serial_port and self.serial_port.is_open:
            self.stop_serial()
        else:
            self.start_serial()

    def start_serial(self):
        port = self.port_combo.get()
        if not port or "No Ports" in port:
            messagebox.showwarning("Port Error", "Please select a valid COM port.")
            return

        try:
            self.serial_port = serial.Serial(port, 115200, timeout=1)
            self.is_running = True
            threading.Thread(target=self.read_serial_worker, daemon=True).start()

            self.connect_btn.configure(text="Disconnect", fg_color="#ef4444", hover_color="#dc2626")
            self.status_pill.configure(text=f"● {port} Connected", fg_color="#10b981")
            self.log_to_console(f"Connected to {port} at 115200 baud.")
        except serial.SerialException as e:
            messagebox.showerror("Connection Error", str(e))
            self.log_to_console(f"[SERIAL ERROR] Could not open {port}: {e}")

    def stop_serial(self):
        self.is_running = False
        if self.serial_port:
            try:
                self.serial_port.close()
            except Exception:
                pass
        self.serial_port = None
        self.connect_btn.configure(text="Connect Hardware", fg_color="#10b981", hover_color="#059669")
        self.status_pill.configure(text="● Disconnected", fg_color="#ef4444")
        self.log_to_console("Hardware disconnected.")

    def read_serial_worker(self):
        while self.is_running:
            try:
                if not self.serial_port or not self.serial_port.is_open:
                    break
                raw_line = self.serial_port.readline().decode(errors="ignore").strip()
                if raw_line:
                    self.gui_queue.put(raw_line)
            except serial.SerialException as e:
                self.gui_queue.put(f"[SERIAL ERROR] {e}")
                break

    def process_queue(self):
        while not self.gui_queue.empty():
            line = self.gui_queue.get()
            self.log_to_console(line)
            if line.startswith("DATA,"):
                parts = line.split(",")[1:]
                self.update_table_telemetry(parts)

        self.after(100, self.process_queue)

    def _send_command(self, cmd):
        try:
            if self.serial_port and self.serial_port.is_open:
                self.serial_port.write((cmd + "\n").encode())
                self.log_to_console(f"> {cmd}")
            else:
                self.log_to_console(f"[SERIAL WRITE] Port closed. Command ignored: {cmd}")
        except serial.SerialException as e:
            self.log_to_console(f"[SERIAL WRITE ERROR] {e}")

    # -----------------------------------------------------------------------
    # Firmware Flashing Subsystem
    # -----------------------------------------------------------------------
    def flash_firmware(self):
        firmware_rel_path = self.assembly_config.get("firmwareFile")
        flash_cmd_template = self.assembly_config.get("flashCommand")

        if not firmware_rel_path or not flash_cmd_template:
            messagebox.showerror("Config Error", "Missing firmwareFile or flashCommand in config.json")
            return

        firmware_abs = resource_path(firmware_rel_path)
        if not os.path.exists(firmware_abs):
            messagebox.showerror("File Not Found", f"Firmware hex file missing:\n{firmware_abs}")
            return

        # Confirmation Dialog
        confirm = messagebox.askyesno(
            "Confirm Firmware Flash",
            f"Are you sure you want to flash '{self.current_assembly_name}'?\n\nTarget File:\n{firmware_rel_path}"
        )
        if not confirm:
            return

        cmd = flash_cmd_template.replace("{firmware_path}", f'"{firmware_abs}"')
        saved_port = self.port_combo.get()

        def run_flash_worker():
            self.log_to_console("---------------------------------------------------")
            self.log_to_console(f"Flashing '{self.current_assembly_name}'...")
            self.log_to_console(f"Binary: {firmware_rel_path}")
            self.log_to_console(f"Command: {cmd}")
            self.log_to_console("---------------------------------------------------")

            # Temporarily pause serial
            self.is_running = False
            if self.serial_port:
                try:
                    self.serial_port.close()
                except Exception:
                    pass
                self.serial_port = None
            self.after(0, lambda: self.connect_btn.configure(text="Connect Hardware", fg_color="#10b981"))
            self.after(0, lambda: self.status_pill.configure(text="● Flashing...", fg_color="#f59e0b"))

            time.sleep(1)
            result = subprocess.run(cmd, shell=True, capture_output=True, text=True, encoding="latin-1")

            if result.stdout:
                self.log_to_console("\n[Programmer Output]\n" + result.stdout)
            if result.stderr:
                self.log_to_console("\n[Programmer Errors]\n" + result.stderr)

            if result.returncode == 0:
                self.log_to_console("\n>>> SUCCESS: Firmware flashed successfully.")
                # Attempt Auto-reconnect
                self.reconnect_serial_worker(saved_port)
            else:
                self.log_to_console(f"\n>>> FAILURE: Flash failed with code {result.returncode}")
                self.after(0, lambda: self.status_pill.configure(text="● Disconnected", fg_color="#ef4444"))

        threading.Thread(target=run_flash_worker, daemon=True).start()

    def reconnect_serial_worker(self, saved_port, retries=5):
        if not saved_port or "No Ports" in saved_port:
            self.after(0, lambda: self.status_pill.configure(text="● Disconnected", fg_color="#ef4444"))
            return

        for attempt in range(1, retries + 1):
            self.log_to_console(f"Attempting to re-establish serial on {saved_port} ({attempt}/{retries})...")
            time.sleep(2)
            try:
                self.serial_port = serial.Serial(saved_port, 115200, timeout=1)
                self.is_running = True
                threading.Thread(target=self.read_serial_worker, daemon=True).start()
                self.after(0, lambda: self.connect_btn.configure(text="Disconnect", fg_color="#ef4444"))
                self.after(0, lambda: self.status_pill.configure(text=f"● {saved_port} Connected", fg_color="#10b981"))
                self.log_to_console(f"Reconnected successfully on {saved_port}!")
                return
            except serial.SerialException:
                pass

        self.log_to_console("Auto-reconnect timeout. Please connect manually.")
        self.after(0, lambda: self.status_pill.configure(text="● Disconnected", fg_color="#ef4444"))

    # -----------------------------------------------------------------------
    # Excel Report Export
    # -----------------------------------------------------------------------
    def export_report(self):
        if not self.param_rows:
            messagebox.showwarning("Export Warning", "No test parameter data available to export.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            initialfile=f"TestReport_{self.current_assembly_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        if not path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            if ws is None:
                ws = wb.create_sheet("Test Results")
            else:
                ws.title = "Test Results"
            assert isinstance(ws, Worksheet)

            # Title Block
            ws.append(["Orbit & Skyline - AssemblyCheck Pro Verification Report"])
            ws.append([f"Assembly: {self.current_assembly_name}", "", "", "", f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"])
            ws.append([])

            # Header Row
            headers = ["Test Parameter", "Min Limit", "Measured", "Max Limit", "Verdict"]
            ws.append(headers)

            # Styling definitions
            header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
            header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
            pass_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
            fail_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            pass_font = Font(name="Segoe UI", size=10, bold=True, color="065F46")
            fail_font = Font(name="Segoe UI", size=10, bold=True, color="991B1B")

            for col_idx in range(1, 6):
                cell = ws.cell(row=4, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left")

            # Data rows
            for p_name, p_data in self.param_rows.items():
                measured_text = p_data["measured_lbl"].cget("text")
                min_val = p_data["min"]
                max_val = p_data["max"]

                try:
                    m_float = float(measured_text)
                    verdict = "PASS" if (min_val <= m_float <= max_val) else "FAIL"
                except ValueError:
                    verdict = "N/A"

                ws.append([p_name, min_val, measured_text, max_val, verdict])
                curr_row = ws.max_row

                # Format Verdict Cell
                verdict_cell = ws.cell(row=curr_row, column=5)
                if verdict == "PASS":
                    verdict_cell.fill = pass_fill
                    verdict_cell.font = pass_font
                elif verdict == "FAIL":
                    verdict_cell.fill = fail_fill
                    verdict_cell.font = fail_font

            # Auto column widths
            for col_idx, col in enumerate(ws.columns, start=1):
                max_len = max(len(str(cell.value or "")) for cell in col)
                col_letter = get_column_letter(col_idx)
                ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

            wb.save(path)
            self.log_to_console(f"Report exported successfully: {path}")
            messagebox.showinfo("Export Successful", f"Test report exported successfully to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Failed", f"Could not write Excel report: {e}")

    # -----------------------------------------------------------------------
    # Logging & Console Helpers
    # -----------------------------------------------------------------------
    def log_to_console(self, msg):
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted = f"[{timestamp}] {msg}\n"
        self.console_textbox.insert("end", formatted)
        self.console_textbox.see("end")

    def clear_console(self):
        self.console_textbox.delete("1.0", "end")

    # -----------------------------------------------------------------------
    # Lifecycle
    # -----------------------------------------------------------------------
    def on_closing(self):
        self.stop_serial()
        self.destroy()


if __name__ == "__main__":
    app = ModernMatchNetworkDashboard()
    app.mainloop()
