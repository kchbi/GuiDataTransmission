#!/usr/bin/env python3
"""
AssemblyCheck Pro Automated Build Script
========================================
Builds a standalone Windows .exe for the Modern CustomTkinter Application.
Run this script to package the app into a single file ready for another PC:
    python build.py
"""

import os
import sys
import subprocess
from pathlib import Path


APP_DIR = Path(__file__).resolve().parent
ROOT_DIR = APP_DIR.parent
SPEC_FILE = APP_DIR / "main.spec"
DIST_DIR = APP_DIR / "dist"
EXE_FILE = DIST_DIR / "AssemblyCheckPro.exe"


def check_and_install_pyinstaller():
    """Ensure PyInstaller is installed."""
    try:
        import importlib
        pyinstaller = importlib.import_module("PyInstaller")
        version = getattr(pyinstaller, "__version__", "detected")
        print(f"[INFO] PyInstaller version {version} detected.")
    except ImportError:
        print("[WARN] PyInstaller is not installed. Installing now via pip...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
            print("[SUCCESS] PyInstaller installed successfully.")
        except subprocess.CalledProcessError as e:
            print(f"[ERROR] Failed to install PyInstaller: {e}")
            sys.exit(1)


def build():
    print("=" * 65)
    print("       Building AssemblyCheck Pro Standalone Executable (.exe)       ")
    print("=" * 65)

    check_and_install_pyinstaller()

    if not SPEC_FILE.exists():
        print(f"[ERROR] Specification file not found: {SPEC_FILE}")
        sys.exit(1)

    print(f"\n[BUILDING] Packaging from: {APP_DIR}")
    print(f"  Spec file:  {SPEC_FILE.name}")
    print("  Please wait while PyInstaller packages the executable...\n")

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--clean",
        "-y",
        "main.spec"
    ]

    try:
        subprocess.run(cmd, cwd=str(APP_DIR), check=True)
    except subprocess.CalledProcessError as e:
        print(f"\n[ERROR] Build failed with exit code {e.returncode}.")
        sys.exit(e.returncode)

    if EXE_FILE.exists():
        size_mb = EXE_FILE.stat().st_size / (1024 * 1024)
        print("\n" + "=" * 65)
        print("[SUCCESS] Build Complete!")
        print(f"  Executable: {EXE_FILE}")
        print(f"  File Size:  {size_mb:.2f} MB")
        print("=" * 65)

        print("\n[HOW TO RUN ON ANOTHER PC]")
        print("1. Copy 'AssemblyCheckPro.exe' from the 'dist' folder to the other PC.")
        print("2. The other PC does NOT need Python or any packages installed.")
        print("3. Ensure the STM32 USB driver / ST-LINK driver is installed on the target PC.")
        print("4. If flashing firmware, install STM32CubeProgrammer on the target PC.")

        if sys.stdin and sys.stdin.isatty():
            open_folder = input("\nWould you like to open the 'dist' folder in File Explorer? (y/N): ").strip().lower()
            if open_folder in ("y", "yes") and os.name == "nt":
                os.startfile(str(DIST_DIR))
    else:
        print(f"\n[WARN] PyInstaller completed, but {EXE_FILE} was not found.")

    if sys.stdin and sys.stdin.isatty():
        input("\nPress Enter to exit...")


if __name__ == "__main__":
    build()
