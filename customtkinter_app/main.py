import os
import sys

# Ensure customtkinter_app directory is on sys.path
app_dir = os.path.dirname(os.path.abspath(__file__))
if app_dir not in sys.path:
    sys.path.insert(0, app_dir)

import time
import customtkinter as ctk
from PIL import Image

from dashboard import ModernMatchNetworkDashboard, resource_path


# ---------------------------------------------------------------------------
# Modern Animated Splash Screen
# ---------------------------------------------------------------------------
class ModernSplashScreen(ctk.CTkToplevel):
    def __init__(self, parent, on_complete):
        super().__init__(parent)

        self.on_complete = on_complete

        # Window properties
        self.overrideredirect(True)
        self.attributes("-topmost", True)

        width = 460
        height = 280

        # Center on screen
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = (screen_w // 2) - (width // 2)
        y = (screen_h // 2) - (height // 2)
        self.geometry(f"{width}x{height}+{x}+{y}")

        # Card container
        self.card = ctk.CTkFrame(
            self,
            corner_radius=16,
            fg_color=("#ffffff", "#0f172a"),
            border_width=2,
            border_color=("#e2e8f0", "#334155")
        )
        self.card.pack(fill="both", expand=True, padx=2, pady=2)

        # Logo
        try:
            dark_logo = resource_path("logo_dark.png")
            light_logo = resource_path("logo_light.png")
            if os.path.exists(dark_logo) and os.path.exists(light_logo):
                img_dark = Image.open(dark_logo)
                img_light = Image.open(light_logo)
                ctk_img = ctk.CTkImage(light_image=img_light, dark_image=img_dark, size=(240, 103))
                logo_lbl = ctk.CTkLabel(self.card, image=ctk_img, text="")
                logo_lbl.pack(pady=(26, 8))
            elif os.path.exists(resource_path("OrbitandSkyline.jpg")):
                img = Image.open(resource_path("OrbitandSkyline.jpg"))
                ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=(240, 103))
                logo_lbl = ctk.CTkLabel(self.card, image=ctk_img, text="")
                logo_lbl.pack(pady=(26, 8))
            else:
                fallback = ctk.CTkLabel(
                    self.card,
                    text="ORBIT & SKYLINE",
                    font=ctk.CTkFont(family="Segoe UI", size=22, weight="bold")
                )
                fallback.pack(pady=(36, 12))
        except Exception:
            fallback = ctk.CTkLabel(
                self.card,
                text="ORBIT & SKYLINE",
                font=ctk.CTkFont(family="Segoe UI", size=22, weight="bold")
            )
            fallback.pack(pady=(36, 12))

        # Title
        self.title_lbl = ctk.CTkLabel(
            self.card,
            text="AssemblyCheck Pro",
            font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"),
            text_color=("#0f172a", "#f8fafc")
        )
        self.title_lbl.pack(pady=(0, 2))

        # Subtitle / Status
        self.status_lbl = ctk.CTkLabel(
            self.card,
            text="Initializing system components...",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color="#94a3b8"
        )
        self.status_lbl.pack(pady=(0, 14))

        # Progress Bar
        self.progress = ctk.CTkProgressBar(
            self.card,
            width=360,
            height=8,
            corner_radius=4,
            progress_color="#2563eb",
            fg_color="#334155"
        )
        self.progress.set(0.1)
        self.progress.pack(pady=(0, 16))

        # Start animation sequence
        self.step = 0
        self.after(200, self.animate_loading)

    def animate_loading(self):
        self.step += 1
        stages = [
            (0.30, "Loading assembly profiles from config.json..."),
            (0.60, "Scanning hardware serial ports..."),
            (0.85, "Configuring hardware telemetry engine..."),
            (1.00, "Starting application...")
        ]

        if self.step <= len(stages):
            target_prog, msg = stages[self.step - 1]
            self.progress.set(target_prog)
            self.status_lbl.configure(text=msg)
            self.after(350, self.animate_loading)
        else:
            self.after(250, self.finish)

    def finish(self):
        self.destroy()
        if self.on_complete:
            self.on_complete()


# ---------------------------------------------------------------------------
# App Bootstrap
# ---------------------------------------------------------------------------
def main():
    # Set default appearance
    ctk.set_appearance_mode("Dark")
    ctk.set_default_color_theme("blue")

    # Main dashboard application is the single root instance
    app = ModernMatchNetworkDashboard()
    app.withdraw()

    def reveal_dashboard():
        app.deiconify()
        app.lift()
        app.focus_force()

    # Splash screen runs as toplevel over the main app
    splash = ModernSplashScreen(app, on_complete=reveal_dashboard)
    app.mainloop()


if __name__ == "__main__":
    main()
