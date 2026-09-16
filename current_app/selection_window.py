import tkinter as tk
from tkinter import ttk, messagebox, Toplevel
import json

from test_dashboard import TestDashboardApp
from gui_flasher import resource_path


class SelectionWindow:
    def __init__(self, root):
        self.root = root
        self.root.title("Select an Option")
        self.root.geometry("300x400")

        try:
            with open(resource_path("config.json"), "r") as f:
                self.config = json.load(f)
        except FileNotFoundError:
            messagebox.showerror("Error", "config.json not found!")
            self.root.quit()
            return
        except json.JSONDecodeError:
            messagebox.showerror("Error", "Invalid config.json format!")
            self.root.quit()
            return

        self.create_widgets()

    def create_widgets(self):
        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill="both", expand=True)

        self.all_assemblies = list(self.config.get("assemblies", {}).keys())

        # Search Bar Frame
        search_frame = ttk.Frame(main_frame)
        search_frame.pack(fill="x", pady=(0, 6))
        ttk.Label(search_frame, text="Search:").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var)
        self.search_entry.pack(side="left", fill="x", expand=True, padx=(6, 0))
        self.search_var.trace_add("write", self.filter_listbox)
        self.search_entry.bind("<Return>", lambda e: self.open_dashboard())

        self.listbox = tk.Listbox(
            main_frame,
            font=("TkDefaultFont", 11)
        )
        self.listbox.pack(pady=5, fill="both", expand=True)
        self.listbox.bind("<Double-Button-1>", lambda e: self.open_dashboard())
        self.listbox.bind("<Return>", lambda e: self.open_dashboard())

        for assembly_name in self.all_assemblies:
            self.listbox.insert(tk.END, assembly_name)

        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill="x", pady=5)

        select_button = ttk.Button(
            button_frame,
            text="Select",
            command=self.open_dashboard
        )
        select_button.pack(side="right", padx=5)

        cancel_button = ttk.Button(
            button_frame,
            text="Cancel",
            command=self.root.quit
        )
        cancel_button.pack(side="right")

    def filter_listbox(self, *args):
        query = self.search_var.get().strip().lower()
        self.listbox.delete(0, tk.END)
        for name in self.all_assemblies:
            if query in name.lower():
                self.listbox.insert(tk.END, name)

    def open_dashboard(self):
        selection_indices = self.listbox.curselection()
        if not selection_indices:
            messagebox.showwarning(
                "No Selection",
                "Please select a match style from the list."
            )
            return

        selected_assembly_name = self.listbox.get(selection_indices[0])

        # Hide selection window
        self.root.withdraw()

        # Open dashboard as Toplevel
        dashboard_window = Toplevel(self.root)
        TestDashboardApp(
            dashboard_window,
            self.config,
            selected_assembly_name
        )
