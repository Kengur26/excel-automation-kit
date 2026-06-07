import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "settings.json")
BG      = "#1e1e2e"
BG2     = "#313244"
BG3     = "#45475a"
FG      = "#cdd6f4"
FG2     = "#bac2de"
ACCENT  = "#89b4fa"
GREEN   = "#a6e3a1"
YELLOW  = "#f9e2af"
PURPLE  = "#cba6f7"
RED     = "#f38ba8"


def load_settings() -> dict:
    if os.path.exists(SETTINGS_FILE):
        try:
            return json.loads(open(SETTINGS_FILE).read())
        except Exception:
            pass
    return {
        "smtp_host": "smtp.gmail.com",
        "smtp_port": "587",
        "smtp_user": "",
        "smtp_pass": "",
        "smtp_to": "",
        "smtp_subject": "Excel Report",
        "api_url": "",
        "output_folder": os.path.expanduser("~/Desktop"),
    }


def save_settings(s: dict):
    open(SETTINGS_FILE, "w").write(json.dumps(s, indent=2))


class ExcelAutomationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Automation Kit — by Mino")
        self.root.geometry("540x640")
        self.root.resizable(False, False)
        self.root.configure(bg=BG)
        self._filepath = None
        self.selected_file = tk.StringVar(value="No file selected")
        self.settings = load_settings()
        self._build_ui()

    def _build_ui(self):
        # Header
        tk.Label(self.root, text="Excel Automation Kit",
                 font=("Segoe UI", 15, "bold"), bg=BG, fg=FG).pack(pady=(16, 0))
        tk.Label(self.root, text="by Mino",
                 font=("Segoe UI", 9), bg=BG, fg="#6c7086").pack()

        # Tabs
        style = ttk.Style()
        style.theme_use("default")
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", background=BG2, foreground=FG2,
                        padding=[16, 6], font=("Segoe UI", 9))
        style.map("TNotebook.Tab", background=[("selected", BG3)],
                  foreground=[("selected", FG)])

        nb = ttk.Notebook(self.root)
        nb.pack(fill="both", expand=True, padx=16, pady=10)

        # Tab 1 — Actions
        tab1 = tk.Frame(nb, bg=BG)
        nb.add(tab1, text="  Actions  ")
        self._build_actions(tab1)

        # Tab 2 — Settings
        tab2 = tk.Frame(nb, bg=BG)
        nb.add(tab2, text="  Settings  ")
        self._build_settings(tab2)

    # ── Actions Tab ───────────────────────────────────────────────────────────

    def _build_actions(self, parent):
        # File picker
        frame = tk.Frame(parent, bg=BG2, padx=12, pady=10)
        frame.pack(fill="x", padx=12, pady=(12, 6))
        tk.Label(frame, text="Excel File:", font=("Segoe UI", 9),
                 bg=BG2, fg=FG2).pack(anchor="w")
        row = tk.Frame(frame, bg=BG2)
        row.pack(fill="x", pady=(4, 0))
        tk.Label(row, textvariable=self.selected_file, font=("Segoe UI", 9),
                 bg=BG2, fg=GREEN, anchor="w", width=40).pack(side="left")
        tk.Button(row, text="📂 Browse", command=self._pick_file,
                  bg=BG3, fg=FG, relief="flat", padx=8,
                  font=("Segoe UI", 9), cursor="hand2").pack(side="right")

        # Buttons
        bf = tk.Frame(parent, bg=BG)
        bf.pack(fill="x", padx=12, pady=4)

        btns = [
            ("🧹   Clean Excel",        self._run_clean,   ACCENT),
            ("📊   Generate Report",    self._run_report,  GREEN),
            ("🔍   Find Anomalies",     self._run_find,    YELLOW),
            ("🌐   Fetch API → Excel",  self._run_api,     PURPLE),
            ("📧   Send by Email",      self._run_email,   RED),
        ]
        for label, cmd, color in btns:
            tk.Button(bf, text=label, command=cmd,
                      bg=BG2, fg=color, font=("Segoe UI", 10),
                      relief="flat", pady=9, cursor="hand2",
                      activebackground=BG3).pack(fill="x", pady=2)

        # Output
        tk.Label(parent, text="Output:", font=("Segoe UI", 8),
                 bg=BG, fg="#6c7086").pack(anchor="w", padx=14)
        self.output = scrolledtext.ScrolledText(
            parent, height=8, font=("Monospace", 9),
            bg="#181825", fg=FG, relief="flat", padx=8, pady=6, state="disabled"
        )
        self.output.pack(fill="x", padx=12, pady=(2, 10))

    # ── Settings Tab ──────────────────────────────────────────────────────────

    def _build_settings(self, parent):
        tk.Label(parent, text="Email (SMTP) Settings",
                 font=("Segoe UI", 10, "bold"), bg=BG, fg=ACCENT).pack(
                 anchor="w", padx=16, pady=(14, 4))

        self._sfields = {}
        email_fields = [
            ("SMTP Host",   "smtp_host"),
            ("Port",        "smtp_port"),
            ("Your Email",  "smtp_user"),
            ("Password",    "smtp_pass"),
            ("Send To",     "smtp_to"),
            ("Subject",     "smtp_subject"),
        ]
        for label, key in email_fields:
            self._setting_row(parent, label, key, secret=(key == "smtp_pass"))

        tk.Label(parent, text="API Settings",
                 font=("Segoe UI", 10, "bold"), bg=BG, fg=PURPLE).pack(
                 anchor="w", padx=16, pady=(14, 4))
        self._setting_row(parent, "API URL", "api_url")

        tk.Label(parent, text="Output Folder",
                 font=("Segoe UI", 10, "bold"), bg=BG, fg=GREEN).pack(
                 anchor="w", padx=16, pady=(14, 4))
        self._setting_row(parent, "Save files to", "output_folder")

        tk.Button(parent, text="💾  Save Settings", command=self._save_settings,
                  bg=GREEN, fg="#1e1e2e", font=("Segoe UI", 10, "bold"),
                  relief="flat", pady=8, cursor="hand2").pack(
                  fill="x", padx=16, pady=16)

    def _setting_row(self, parent, label, key, secret=False):
        row = tk.Frame(parent, bg=BG)
        row.pack(fill="x", padx=16, pady=2)
        tk.Label(row, text=label, width=14, anchor="w",
                 font=("Segoe UI", 9), bg=BG, fg=FG2).pack(side="left")
        e = tk.Entry(row, bg=BG2, fg=FG, relief="flat",
                     insertbackground="white", font=("Segoe UI", 9))
        if secret:
            e.config(show="*")
        e.insert(0, self.settings.get(key, ""))
        e.pack(side="left", fill="x", expand=True, ipady=4, padx=(4, 0))
        self._sfields[key] = e

    def _save_settings(self):
        for key, entry in self._sfields.items():
            self.settings[key] = entry.get()
        save_settings(self.settings)
        messagebox.showinfo("Saved", "Settings saved!")

    # ── Helpers ───────────────────────────────────────────────────────────────

    def _pick_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self._filepath = path
            self.selected_file.set(os.path.basename(path))

    def _log(self, text):
        self.output.configure(state="normal")
        self.output.insert("end", text + "\n")
        self.output.see("end")
        self.output.configure(state="disabled")

    def _clear(self):
        self.output.configure(state="normal")
        self.output.delete("1.0", "end")
        self.output.configure(state="disabled")

    def _get_file(self):
        if not self._filepath:
            messagebox.showwarning("No file", "Please select an Excel file first.")
            return None
        return self._filepath

    def _out(self, suffix):
        folder = self.settings.get("output_folder", os.path.expanduser("~/Desktop"))
        base = os.path.splitext(os.path.basename(self._filepath))[0]
        return os.path.join(folder, f"{base}_{suffix}.xlsx")

    # ── Actions ───────────────────────────────────────────────────────────────

    def _run_clean(self):
        f = self._get_file()
        if not f: return
        out = self._out("clean")
        def go():
            self._clear()
            self._log("🧹 Cleaning...")
            import cleaner
            cleaner.clean_excel(f, out)
            self._log(f"✅ Done! Saved: {out}")
        threading.Thread(target=go, daemon=True).start()

    def _run_report(self):
        f = self._get_file()
        if not f: return
        out = self._out("report")
        def go():
            self._clear()
            self._log("📊 Generating report...")
            import reporter
            reporter.generate_report(f, out)
            self._log(f"✅ Done! Saved: {out}")
        threading.Thread(target=go, daemon=True).start()

    def _run_find(self):
        f = self._get_file()
        if not f: return
        def go():
            self._clear()
            self._log("🔍 Scanning for anomalies...")
            import finder, io, contextlib
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                finder.find_anomalies(f)
            self._log(buf.getvalue())
        threading.Thread(target=go, daemon=True).start()

    def _run_api(self):
        url = self.settings.get("api_url", "").strip()
        if not url:
            messagebox.showwarning("No URL", "Set the API URL in Settings tab first.")
            return
        out = self._out("api_data") if self._filepath else os.path.join(
            self.settings.get("output_folder", os.path.expanduser("~/Desktop")), "api_data.xlsx")
        def go():
            self._clear()
            self._log(f"🌐 Fetching from {url}...")
            import api_to_excel
            api_to_excel.fetch_to_excel(url, out)
            self._log(f"✅ Done! Saved: {out}")
        threading.Thread(target=go, daemon=True).start()

    def _run_email(self):
        f = self._get_file()
        if not f: return
        s = self.settings
        if not s.get("smtp_user") or not s.get("smtp_to"):
            messagebox.showwarning("No settings", "Fill in Email settings in the Settings tab first.")
            return
        def go():
            self._clear()
            self._log(f"📧 Sending to {s['smtp_to']}...")
            import emailer
            emailer.send_excel(
                smtp_host=s["smtp_host"], port=int(s["smtp_port"]),
                user=s["smtp_user"], password=s["smtp_pass"],
                to_email=s["smtp_to"], subject=s["smtp_subject"],
                excel_path=f,
            )
            self._log(f"✅ Email sent to {s['smtp_to']}!")
        threading.Thread(target=go, daemon=True).start()


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelAutomationApp(root)
    root.mainloop()
