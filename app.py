"""
Certificate Generator
Connects to Google Sheets, overlays data onto a certificate image template,
and exports one PDF per row.
"""
import io
import os
import re
import sys
import json
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import gspread
import requests
from google.oauth2.service_account import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials as UserCredentials
from PIL import Image, ImageDraw, ImageFont

SCOPES = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]

# ---- Auto-update settings ----
APP_VERSION = "1.0.0"  # Bump this when you release a new version
GITHUB_REPO = "ninjasaransh/certificate-generator"  # leave empty to disable updates


def app_dir():
    """Directory where config files live: next to the exe (frozen) or next to app.py."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


CREDENTIALS_FILE = os.path.join(app_dir(), "credentials.json")
TOKEN_FILE = os.path.join(app_dir(), "token.json")
LAYOUT_FILE = os.path.join(app_dir(), "layout.json")

# Default font (falls back gracefully)
DEFAULT_FONT_PATH = "arial.ttf"


def load_layout():
    if os.path.exists(LAYOUT_FILE):
        with open(LAYOUT_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_layout(layout):
    with open(LAYOUT_FILE, "w", encoding="utf-8") as f:
        json.dump(layout, f, indent=2)


def parse_version(v):
    """Turn '1.2.3' into a comparable tuple (1, 2, 3)."""
    try:
        return tuple(int(p) for p in v.strip().lstrip("v").split("."))
    except ValueError:
        return (0,)


class CertificateApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Certificate Generator v{APP_VERSION}")
        self.root.geometry("1000x700")

        self.template_path = tk.StringVar()
        self.sheet_url = tk.StringVar()
        self.output_dir = tk.StringVar(value=os.path.join(app_dir(), "output"))
        self.layout = load_layout()  # {column_name: {"x": int, "y": int, "size": int, "color": str}}
        self.rows = []
        self.headers = []
        self.gc = None

        self._build_ui()

    # ---------- UI ----------
    def _build_ui(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill="both", expand=True)

        # --- Config panel ---
        cfg = ttk.LabelFrame(main, text="Configuration", padding=10)
        cfg.pack(fill="x")

        ttk.Label(cfg, text="Certificate template (PNG/JPG):").grid(row=0, column=0, sticky="w")
        ttk.Entry(cfg, textvariable=self.template_path, width=60).grid(row=0, column=1, sticky="ew", padx=5)
        ttk.Button(cfg, text="Browse", command=self._browse_template).grid(row=0, column=2)

        ttk.Label(cfg, text="Google Sheet URL:").grid(row=1, column=0, sticky="w", pady=5)
        ttk.Entry(cfg, textvariable=self.sheet_url, width=60).grid(row=1, column=1, sticky="ew", padx=5, pady=5)
        ttk.Button(cfg, text="Connect & Load", command=self._load_sheet).grid(row=1, column=2, pady=5)

        ttk.Label(cfg, text="Output folder:").grid(row=2, column=0, sticky="w")
        ttk.Entry(cfg, textvariable=self.output_dir, width=60).grid(row=2, column=1, sticky="ew", padx=5)
        ttk.Button(cfg, text="Browse", command=self._browse_output).grid(row=2, column=2)

        # --- Layout editor ---
        layout_frame = ttk.LabelFrame(main, text="Field Positions (click on the preview to place a field)", padding=10)
        layout_frame.pack(fill="both", expand=True, pady=10)

        left = ttk.Frame(layout_frame)
        left.pack(side="left", fill="y", padx=(0, 10))

        ttk.Label(left, text="Sheet columns:").pack(anchor="w")
        self.column_listbox = tk.Listbox(left, width=25, height=15)
        self.column_listbox.pack(fill="y", expand=True)
        self.column_listbox.bind("<<ListboxSelect>>", self._on_column_select)

        ttk.Label(left, text="Font size:").pack(anchor="w", pady=(10, 0))
        self.font_size_var = tk.IntVar(value=40)
        ttk.Spinbox(left, from_=8, to=200, textvariable=self.font_size_var, width=10).pack(anchor="w")

        ttk.Label(left, text="Text color:").pack(anchor="w", pady=(10, 0))
        self.color_var = tk.StringVar(value="#000000")
        color_entry = ttk.Entry(left, textvariable=self.color_var, width=10)
        color_entry.pack(anchor="w")

        ttk.Button(left, text="Save Layout", command=self._save_layout).pack(fill="x", pady=10)
        ttk.Button(left, text="Clear Layout", command=self._clear_layout).pack(fill="x")

        # Preview canvas
        right = ttk.Frame(layout_frame)
        right.pack(side="left", fill="both", expand=True)
        self.canvas = tk.Canvas(right, bg="#dddddd", cursor="crosshair")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Button-1>", self._on_canvas_click)
        self._preview_image = None

        # --- Generate ---
        bottom = ttk.Frame(main)
        bottom.pack(fill="x")
        self.progress = ttk.Progressbar(bottom, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 10))
        ttk.Button(bottom, text="Generate PDFs", command=self._generate).pack(side="right")

        self.status_var = tk.StringVar(value="Ready. Connect to a sheet to begin.")
        ttk.Label(main, textvariable=self.status_var).pack(fill="x", pady=(5, 0))

        ttk.Button(bottom, text="Version History...", command=self._show_versions).pack(side="right", padx=(0, 5))

        # Check for updates in the background after the UI is shown
        self.root.after(2000, self._check_for_updates)

    # ---------- Auto-update ----------
    def _check_for_updates(self):
        if not GITHUB_REPO:
            return  # Updates disabled

        def check():
            try:
                resp = requests.get(
                    f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
                    headers={"User-Agent": "CertificateGenerator"},
                    timeout=10,
                )
                resp.raise_for_status()
                tag = resp.json().get("tag_name", "").strip().lstrip("v")
                if tag and parse_version(tag) > parse_version(APP_VERSION):
                    # Find the exe asset in the release
                    assets = resp.json().get("assets", [])
                    exe_asset = next(
                        (a for a in assets if a.get("name", "").endswith(".exe")), None
                    )
                    self.root.after(
                        0, lambda: self._prompt_update(tag, exe_asset["browser_download_url"] if exe_asset else None)
                    )
            except Exception:
                pass  # Silent fail — never block the app on update checks

        threading.Thread(target=check, daemon=True).start()

    def _prompt_update(self, new_version, download_url):
        if download_url:
            msg = (
                f"A new version (v{new_version}) is available! "
                f"You are running v{APP_VERSION}.\n\n"
                "Update now? The new version will be downloaded and launched."
            )
        else:
            msg = (
                f"A new version (v{new_version}) is available! "
                f"You are running v{APP_VERSION}.\n\n"
                "No exe was found in the release — please download it from GitHub."
            )
        if not messagebox.askyesno("Update Available", msg):
            return

        if not download_url:
            import webbrowser
            webbrowser.open(f"https://github.com/{GITHUB_REPO}/releases/latest")
            return

        try:
            self.status_var.set(f"Downloading v{new_version}...")
            self.root.update_idletasks()
            self._download_and_swap(download_url)
        except Exception as e:
            messagebox.showerror("Update failed", f"Could not download the update:\n{e}")
            self.status_var.set("Update failed.")

    def _show_versions(self):
        """Let the user install ANY published version — including rolling back."""
        if not GITHUB_REPO:
            messagebox.showinfo("Version History", "Update checking is disabled (no GitHub repo configured).")
            return

        def fetch():
            try:
                resp = requests.get(
                    f"https://api.github.com/repos/{GITHUB_REPO}/releases",
                    headers={"User-Agent": "CertificateGenerator"},
                    timeout=10,
                )
                resp.raise_for_status()
                releases = resp.json()
                self.root.after(0, lambda: self._version_dialog(releases))
            except Exception as e:
                self.root.after(0, lambda: messagebox.showerror("Error", f"Could not load versions:\n{e}"))

        self.status_var.set("Loading version history...")
        threading.Thread(target=fetch, daemon=True).start()

    def _version_dialog(self, releases):
        self.status_var.set(f"Running v{APP_VERSION}")
        if not releases:
            messagebox.showinfo("Version History", "No releases published yet.")
            return

        win = tk.Toplevel(self.root)
        win.title("Version History")
        win.geometry("450x350")
        win.transient(self.root)

        ttk.Label(win, text=f"Currently running: v{APP_VERSION}").pack(pady=5)
        listbox = tk.Listbox(win)
        listbox.pack(fill="both", expand=True, padx=10)
        scrollbar = ttk.Scrollbar(win, command=listbox.yview)
        listbox.configure(yscrollcommand=scrollbar.set)
        scrollbar.place_forget()  # listbox has its own scrollbar on Windows

        entries = []  # (tag, exe_url)
        for rel in releases:
            tag = rel.get("tag_name", "?").lstrip("v")
            exe = next((a for a in rel.get("assets", []) if a.get("name", "").endswith(".exe")), None)
            url = exe["browser_download_url"] if exe else None
            marker = "  (current)" if tag == APP_VERSION else ""
            listbox.insert(tk.END, f"v{tag}{marker}")
            entries.append((tag, url))

        def install():
            sel = listbox.curselection()
            if not sel:
                return
            tag, url = entries[sel[0]]
            if tag == APP_VERSION:
                messagebox.showinfo("Version History", "You are already running this version.")
                return
            if not url:
                messagebox.showwarning("No file", f"Release v{tag} has no exe attached.")
                return
            if not messagebox.askyesno("Confirm", f"Install v{tag}? The app will restart."):
                return
            win.destroy()
            try:
                self.status_var.set(f"Downloading v{tag}...")
                self.root.update_idletasks()
                self._download_and_swap(url)
            except Exception as e:
                messagebox.showerror("Install failed", f"Could not download v{tag}:\n{e}")
                self.status_var.set("Install failed.")

        ttk.Button(win, text="Install Selected Version", command=install).pack(pady=10)

    def _download_and_swap(self, download_url):
        """Download the exe from download_url, replace the running one, relaunch."""
        new_exe = os.path.join(app_dir(), "CertificateGenerator_new.exe")
        with requests.get(download_url, stream=True, timeout=60) as r:
            r.raise_for_status()
            with open(new_exe, "wb") as f:
                for chunk in r.iter_content(chunk_size=1024 * 256):
                    f.write(chunk)

        if getattr(sys, "frozen", False):
            # Replace self: write a tiny helper batch script that waits for
            # this process to exit, swaps the exe, and relaunches.
            current_exe = sys.executable
            bat = os.path.join(app_dir(), "_update.bat")
            with open(bat, "w") as f:
                f.write(
                    "@echo off\r\n"
                    f":wait\r\n"
                    f'tasklist /FI "PID eq {os.getpid()}" | find "{os.getpid()}" >nul\r\n'
                    "if not errorlevel 1 (\r\n  timeout /t 1 /nobreak >nul\r\n  goto wait\r\n)\r\n"
                    f'move /Y "{new_exe}" "{current_exe}" >nul\r\n'
                    f'start "" "{current_exe}"\r\n'
                    'del "%~f0"\r\n'
                )
            subprocess.Popen(["cmd", "/c", bat], cwd=app_dir(), creationflags=0x08000000)
            self.root.destroy()
        else:
            # Running from source: just tell the user to rebuild
            messagebox.showinfo(
                "Update",
                "Running from source — pull the latest app.py and run it again.",
            )

    # ---------- Actions ----------
    def _browse_template(self):
        path = filedialog.askopenfilename(filetypes=[("Images", "*.png *.jpg *.jpeg")])
        if path:
            self.template_path.set(path)
            self._load_preview()

    def _browse_output(self):
        path = filedialog.askdirectory()
        if path:
            self.output_dir.set(path)

    def _authenticate(self):
        """OAuth flow: uses credentials.json (desktop client) and caches token.json."""
        if not os.path.exists(CREDENTIALS_FILE):
            return None  # No credentials — will try public access instead

        creds = None
        if os.path.exists(TOKEN_FILE):
            creds = UserCredentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
            if creds and creds.valid:
                return gspread.authorize(creds)
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
            creds = flow.run_local_server(port=0)

        with open(TOKEN_FILE, "w") as f:
            f.write(creds.to_json())
        return gspread.authorize(creds)

    def _load_sheet(self):
        url = self.sheet_url.get().strip()
        if not url:
            messagebox.showwarning("Missing URL", "Please paste your Google Sheet URL.")
            return
        try:
            gc = self._authenticate()
            if gc is not None:
                self.gc = gc
                sh = self.gc.open_by_url(url)
            else:
                # No credentials.json — try public ("anyone with the link") access
                key = self._extract_sheet_key(url)
                if not key:
                    messagebox.showerror(
                        "Invalid URL",
                        "Could not find a sheet key in that URL.\n\n"
                        "Make sure you pasted the full Google Sheet link, e.g.\n"
                        "https://docs.google.com/spreadsheets/d/EDIT_ID/view",
                    )
                    return
                self.gc = self._public_client(key)
                sh = self.gc.open_by_key(key)

            ws = sh.sheet1
            data = ws.get_all_values()
            if not data:
                messagebox.showwarning("Empty sheet", "The first sheet has no data.")
                return
            self.headers = data[0]
            self.rows = data[1:]
            self.column_listbox.delete(0, tk.END)
            for h in self.headers:
                self.column_listbox.insert(tk.END, h)
            self._load_preview()
            self.status_var.set(f"Loaded {len(self.rows)} rows from Google Sheet.")
        except Exception as e:
            msg = str(e)
            if "401" in msg or "unauthenticated" in msg.lower():
                msg += (
                    "\n\nThis sheet is private. To use it, share the sheet in Google Sheets:"
                    "\nShare → 'Anyone with the link' → Viewer.\n"
                    "Or place a credentials.json next to the app for private access."
                )
            messagebox.showerror("Error", f"Could not load sheet:\n{msg}")

    @staticmethod
    def _extract_sheet_key(url):
        """Pull the spreadsheet ID out of a Google Sheets URL."""
        m = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", url)
        if m:
            return m.group(1)
        # Maybe the user pasted just the key
        if re.fullmatch(r"[a-zA-Z0-9_-]{20,}", url):
            return url
        return None

    @staticmethod
    def _public_client(key):
        """Build a gspread client that reads a public sheet via the gviz CSV export.

        Works for sheets shared as 'Anyone with the link' — no Google login needed.
        """
        export_url = f"https://docs.google.com/spreadsheets/d/{key}/gviz/tq?tqx=out:csv&sheet="

        class _PublicWorksheet:
            def __init__(self, sheet_name=""):
                self._url = export_url + requests.utils.quote(sheet_name)

            def get_all_values(self):
                resp = requests.get(self._url, timeout=30)
                resp.raise_for_status()
                import csv
                reader = csv.reader(io.StringIO(resp.text))
                return [row for row in reader]

        class _PublicSpreadsheet:
            sheet1 = _PublicWorksheet("")

        return _PublicSpreadsheet()

    def _load_preview(self):
        path = self.template_path.get()
        if path and os.path.exists(path):
            img = Image.open(path).convert("RGB")
            self._preview_image = img
            self._draw_preview()

    def _draw_preview(self):
        self.canvas.delete("all")
        if not self._preview_image:
            return
        # Scale preview to fit canvas
        cw = self.canvas.winfo_width() or 600
        ch = self.canvas.winfo_height() or 400
        iw, ih = self._preview_image.size
        scale = min(cw / iw, ch / ih, 1.0)
        disp = self._preview_image.resize((int(iw * scale), int(ih * scale)))
        self._preview_scale = scale
        self._preview_tk = ImageTk_image(disp)
        self.canvas.create_image(0, 0, anchor="nw", image=self._preview_tk)

        # Draw existing layout markers
        for col, pos in self.layout.items():
            x = pos["x"] * scale
            y = pos["y"] * scale
            self.canvas.create_rectangle(x, y, x + 120, y + 30, outline="red", dash=(4, 2))
            self.canvas.create_text(x + 2, y + 2, anchor="nw", text=col, fill="red", font=("Arial", 9))

    def _on_column_select(self, event):
        sel = self.column_listbox.curselection()
        if not sel:
            return
        col = self.column_listbox.get(sel[0])
        if col in self.layout:
            self.font_size_var.set(self.layout[col].get("size", 40))
            self.color_var.set(self.layout[col].get("color", "#000000"))
        self.status_var.set(f"Selected '{col}' — click on the preview to set its position.")

    def _on_canvas_click(self, event):
        sel = self.column_listbox.curselection()
        if not sel:
            self.status_var.set("Select a column first, then click to place it.")
            return
        col = self.column_listbox.get(sel[0])
        scale = getattr(self, "_preview_scale", 1.0)
        self.layout[col] = {
            "x": int(event.x / scale),
            "y": int(event.y / scale),
            "size": self.font_size_var.get(),
            "color": self.color_var.get(),
        }
        self._draw_preview()
        self.status_var.set(f"Placed '{col}' at ({self.layout[col]['x']}, {self.layout[col]['y']}).")

    def _save_layout(self):
        save_layout(self.layout)
        self.status_var.set(f"Layout saved ({len(self.layout)} fields) to layout.json")

    def _clear_layout(self):
        self.layout.clear()
        self._draw_preview()
        self.status_var.set("Layout cleared.")

    def _get_font(self, size):
        try:
            return ImageFont.truetype(DEFAULT_FONT_PATH, size)
        except OSError:
            return ImageFont.load_default()

    def _generate(self):
        if not self.rows:
            messagebox.showwarning("No data", "Connect to a Google Sheet first.")
            return
        if not self.template_path.get() or not os.path.exists(self.template_path.get()):
            messagebox.showwarning("No template", "Select a certificate template image first.")
            return
        if not self.layout:
            messagebox.showwarning("No layout", "Place at least one field on the template.")
            return

        out = self.output_dir.get()
        os.makedirs(out, exist_ok=True)
        template = Image.open(self.template_path.get()).convert("RGB")

        self.progress["maximum"] = len(self.rows)
        errors = 0
        for i, row in enumerate(self.rows):
            try:
                img = template.copy()
                draw = ImageDraw.Draw(img)
                for col, pos in self.layout.items():
                    if col not in self.headers:
                        continue
                    idx = self.headers.index(col)
                    text = row[idx] if idx < len(row) else ""
                    font = self._get_font(pos.get("size", 40))
                    draw.text((pos["x"], pos["y"]), text, fill=pos.get("color", "#000000"), font=font)

                # Name the file from the first column, or row number
                name = row[0].strip() if row and row[0].strip() else f"certificate_{i+1}"
                safe = "".join(c for c in name if c.isalnum() or c in " -_").strip()
                buf = io.BytesIO()
                img.save(buf, format="PDF", resolution=150.0)
                with open(os.path.join(out, f"{safe}.pdf"), "wb") as f:
                    f.write(buf.getvalue())
            except Exception as e:
                errors += 1
                print(f"Row {i+1} failed: {e}")
            self.progress["value"] = i + 1
            self.root.update_idletasks()

        self.status_var.set(f"Done! {len(self.rows) - errors} PDFs written to {out}" + (f" ({errors} errors)" if errors else ""))
        messagebox.showinfo("Complete", f"Generated {len(self.rows) - errors} PDFs in:\n{out}")


def ImageTk_image(pil_img):
    """Convert PIL image to a Tkinter-compatible image."""
    from PIL import ImageTk
    return ImageTk.PhotoImage(pil_img)


if __name__ == "__main__":
    root = tk.Tk()
    app = CertificateApp(root)
    root.mainloop()