import json
import subprocess
import os
import sys
import threading

# ---------------- PYINSTALLER SAFE PATH ----------------
def resource_path(relative_path):
    meipass = getattr(sys, '_MEIPASS', None)
    if meipass is not None:
        return os.path.join(meipass, relative_path)
    root_candidate = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", relative_path))
    if os.path.exists(root_candidate):
        return root_candidate
    return os.path.join(os.path.abspath(os.path.dirname(__file__)), relative_path)

# ---------------- CONFIG ----------------
CONFIG_FILE = "config.json"

def load_config():
    try:
        with open(resource_path(CONFIG_FILE), "r") as f:
            return json.load(f)
    except FileNotFoundError:
        print(f"ERROR: Configuration file '{CONFIG_FILE}' not found.")
        return None
    except json.JSONDecodeError:
        print(f"ERROR: Could not decode JSON from '{CONFIG_FILE}'. Please check its format.")
        return None

def present_choices(assemblies):
    print("Please select the assembly to test:")
    for i, assembly in enumerate(assemblies):
        print(f"  {i + 1}: {assembly['assemblyName']}")

    while True:
        try:
            choice = int(input("Enter choice number: "))
            if 1 <= choice <= len(assemblies):
                return choice - 1
            else:
                print("Invalid choice. Please try again.")
        except ValueError:
            print("Invalid input. Please enter a number.")

def flash_firmware(self):
    firmware = resource_path(self.assembly_config['firmwareFile'])
    cmd = self.assembly_config['flashCommand'].replace(
        "{firmware_path}", f'"{firmware}"'
    )

    def log(message):
        self.root.after(0, lambda m=message: self.log_to_monitor(m + "\n"))

    def run():
        log("---------------------------------------------------")
        log(f"Flashing '{self.assembly_name}'...")
        log(f"Firmware: {self.assembly_config['firmwareFile']}")
        log(f"Executing: {cmd}")
        log("---------------------------------------------------")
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
        else:
            log("\n--- FAILURE ---")
            log(f"An error occurred (return code: {result.returncode}).")

    threading.Thread(target=run, daemon=True).start()

# ---------------- MAIN ----------------
if __name__ == "__main__":
    assemblies = load_config()

    if assemblies:
        selected_index = present_choices(assemblies)
        selected_assembly = assemblies[selected_index]
        flash_firmware(selected_assembly)

    input("\nPress Enter to exit.")
