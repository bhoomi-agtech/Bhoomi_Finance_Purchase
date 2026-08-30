"""
Bhoomi GRN Tool — GUI. Five tabs:

  Tab 1: Pull GRN Data           -> grn_core.pull_grn()              (doc 1)
  Tab 2: GRN Review Report       -> grn_core.build_review_report()   (doc 1)
  Tab 3: Purchase Reconciliation -> reconciliation_core.build_reconciliation()
                                     (doc 2)
  Tab 4: Purchase Import         -> purchase_import_core - non-registered
                                     vendor GRN consolidation and Zoho Bill
                                     upload prep (doc 3). Two stages: build
                                     an Import file for review/correction,
                                     then build the final Zoho-upload-ready
                                     file from it. The actual Zoho upload
                                     (doc 3 Step 21) is never done here.
  Tab 5: Verification            -> verification_core.verify() - compares
                                     any of Tabs 1-4's own output against a
                                     manually-prepared reference file and
                                     reports what matches, what differs,
                                     what's missing, what's extra.

Both API calls run in a background thread so the window never freezes -
Odoo calls can take anywhere from a few seconds to over a minute for a
wide date range. Progress lines are queued from the background thread and
drained into the result box on the main thread via root.after() polling,
since tkinter widgets are not thread-safe to touch directly from a
worker thread.

Same "never guess, always flag" and read-only principles as the Purchase
Converter Tool - see grn_core.py's own docstring and NOTES_technical.md
for what's verified and what's still open.
"""

import json
import os
import queue
import sys
import threading
import traceback
from datetime import datetime

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import grn_core as gc
import reconciliation_core as rc
import zoho_core as zc
import verification_core as vc
import purchase_import_core as pic

APP_TITLE = "Bhoomi Purchase Automation Tool"
CONFIG_FILENAME = "grn_tool_settings.json"

# Sampled directly from the real logo file (bhoomi_logo.png), not
# guessed - #40673B is the dominant green across the sprout mark and
# "bhoomi" wordmark (4000+ matching pixels checked), #66453E the
# secondary brown/maroon used in the outline. Only the green is used as
# an accent colour here per the "white and green" request; the brown is
# kept as a constant in case it's wanted somewhere later rather than
# re-deriving it.
BRAND_GREEN = "#40673B"
BRAND_GREEN_DARK = "#2E4C2A"  # for hover/active states - same hue, darker
BRAND_BROWN = "#66453E"
BG_WHITE = "#FFFFFF"


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def resource_path(filename):
    # Different from app_dir(): a PyInstaller --onefile exe unpacks its
    # BUNDLED data files (added via --add-data) into a temporary
    # directory at runtime (sys._MEIPASS), not next to the exe itself.
    # app_dir() is for where to WRITE output/settings (next to the exe,
    # where the user can find them); this is for READING something we
    # shipped inside the exe, like the window icon.
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, filename)


def config_path():
    return os.path.join(app_dir(), CONFIG_FILENAME)


def get_output_base_dir(settings):
    """Where every tab's generated output goes, under a per-run
    subfolder (see make_run_output_dir()). User-configurable from the
    Setup tab; defaults to app_dir() (next to the program) if never
    set, so this is fully backward compatible with every output path
    that existed before this setting did."""
    base = settings.get("output_base_dir", "").strip()
    return base if base else app_dir()


def make_run_output_dir(settings, date_label):
    """Creates (if needed) and returns
    <output base>/Automation_Outputs_Run_<date_label> - one shared
    folder per run, so re-running the same date range lands in the same
    folder and overwrites its own prior output, same as every output
    file already did before this folder structure existed. date_label
    is normally a date range ("2026-08-07_to_2026-08-20"); tabs with no
    date range of their own (Verification) use today's date instead."""
    run_dir = os.path.join(get_output_base_dir(settings), f"Automation_Outputs_Run_{date_label}")
    os.makedirs(run_dir, exist_ok=True)
    return run_dir


def load_settings():
    path = config_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_settings(settings):
    try:
        with open(config_path(), "w", encoding="utf-8") as f:
            json.dump(settings, f, indent=2)
    except Exception:
        pass


def log_error(exc):
    try:
        log_path = os.path.join(app_dir(), "grn_tool_error_log.txt")
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"\n--- {datetime.now().isoformat()} ---\n")
            f.write("".join(traceback.format_exception(type(exc), exc, exc.__traceback__)))
    except Exception:
        pass


def friendly_save_error(exc, out_path):
    """Turn a raw save exception into a plain-English message. The most
    common real-world case for this non-technical audience is simply
    having the output file already open in Excel from a previous run."""
    if isinstance(exc, PermissionError):
        filename = os.path.basename(out_path)
        return (
            f"Could not save the file because it's currently open:\n\n"
            f"{filename}\n\n"
            f"Please close it in Excel, then click the button to try again."
        )
    return f"Could not save the file:\n\n{exc}"


def validate_date(text):
    """Returns (ok, message)."""
    try:
        datetime.strptime(text.strip(), "%Y-%m-%d")
        return True, ""
    except ValueError:
        return False, "Please enter a date as YYYY-MM-DD, e.g. 2026-07-01"


class DateRangeTab(tk.Frame):
    """Shared layout for both tabs: From/To date entries, a run button, a
    result box, and a background-thread runner. Subclasses provide the
    actual work function and output-writing function."""

    TAB_TITLE = ""
    INSTRUCTIONS = ""
    RUN_BUTTON_TEXT = ""
    OUTPUT_NAME_PREFIX = ""

    def __init__(self, parent, settings, settings_key):
        super().__init__(parent)
        self.settings = settings
        self.settings_key = settings_key
        self.msg_queue = queue.Queue()
        self.worker_thread = None
        self.build_ui()
        self.poll_queue()

    def build_ui(self):
        instructions = tk.Label(
            self, text=self.INSTRUCTIONS, justify="left", fg="#333333",
            font=("Segoe UI", 10), wraplength=740,
        )
        instructions.pack(anchor="w", padx=16, pady=(12, 12))

        date_frame = tk.LabelFrame(self, text="Date range (local calendar dates)", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        date_frame.pack(fill="x", padx=16, pady=8)

        tk.Label(date_frame, text="From:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.from_var = tk.StringVar(value=self.settings.get(f"{self.settings_key}_from", ""))
        tk.Entry(date_frame, textvariable=self.from_var, width=14).grid(row=0, column=1, padx=(0, 24))

        tk.Label(date_frame, text="To:").grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.to_var = tk.StringVar(value=self.settings.get(f"{self.settings_key}_to", ""))
        tk.Entry(date_frame, textvariable=self.to_var, width=14).grid(row=0, column=3)

        tk.Label(date_frame, text="Format: YYYY-MM-DD (e.g. 2026-07-01)", fg="#777777", font=("Segoe UI", 9)).grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(6, 0)
        )

        self.run_btn = tk.Button(
            self, text=self.RUN_BUTTON_TEXT, command=self.on_run,
            bg=BRAND_GREEN, fg="white", activebackground=BRAND_GREEN_DARK, activeforeground="white", font=("Segoe UI", 13, "bold"), height=2,
        )
        self.run_btn.pack(fill="x", padx=16, pady=16)

        result_frame = tk.LabelFrame(self, text="Result", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        result_frame.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.result_text = tk.Text(result_frame, height=14, wrap="word", state="disabled",
                                    bg=BG_WHITE, font=("Consolas", 10))
        self.result_text.pack(fill="both", expand=True)

    def set_result_text(self, text):
        self.result_text.config(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.insert("1.0", text)
        self.result_text.config(state="disabled")

    def append_result_text(self, line):
        self.result_text.config(state="normal")
        self.result_text.insert("end", line + "\n")
        self.result_text.see("end")
        self.result_text.config(state="disabled")

    def poll_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self.append_result_text(payload)
                elif kind == "done":
                    self.on_worker_done(payload)
                elif kind == "error":
                    self.on_worker_error(payload)
        except queue.Empty:
            pass
        self.after(150, self.poll_queue)

    def on_run(self):
        from_date = self.from_var.get().strip()
        to_date = self.to_var.get().strip()
        for label, value in (("From", from_date), ("To", to_date)):
            ok, msg = validate_date(value)
            if not ok:
                messagebox.showwarning(APP_TITLE, f"{label} date: {msg}")
                return

        self.settings[f"{self.settings_key}_from"] = from_date
        self.settings[f"{self.settings_key}_to"] = to_date
        save_settings(self.settings)

        self.run_btn.config(state="disabled", text="Working ...")
        self.set_result_text("")
        self.worker_thread = threading.Thread(
            target=self.run_worker, args=(from_date, to_date), daemon=True
        )
        self.worker_thread.start()

    def run_worker(self, from_date, to_date):
        def log(line):
            self.msg_queue.put(("log", line))
        try:
            result = self.do_work(from_date, to_date, log)
            self.msg_queue.put(("done", (result, from_date, to_date)))
        except (gc.OdooConnectionError, zc.ZohoConnectionError) as e:
            self.msg_queue.put(("error", str(e)))
        except Exception as e:
            log_error(e)
            self.msg_queue.put(("error", f"Something went wrong:\n\n{e}\n\nA detailed log was saved next to this program."))

    def on_worker_error(self, message):
        self.run_btn.config(state="normal", text=self.RUN_BUTTON_TEXT)
        messagebox.showerror(APP_TITLE, message)

    # Overridden by subclasses
    def do_work(self, from_date, to_date, log):
        raise NotImplementedError

    def on_worker_done(self, payload):
        raise NotImplementedError


class SetupTab(tk.Frame):
    """Lets a non-technical user paste in the Odoo API key without ever
    touching PowerShell or an environment variable - see grn_core.py's
    save_api_key()/CONFIG_FILE comment for why this is a private settings
    file instead of a real env var."""

    def __init__(self, parent, settings, on_key_saved=None):
        super().__init__(parent)
        self.settings = settings
        self.on_key_saved = on_key_saved
        self.show_key = tk.BooleanVar(value=False)

        # This tab's content has already outgrown a single screen once
        # (Odoo + Zoho + Output Folder sections pushed the Output
        # Folder's own Browse button below the visible window, with no
        # way to reach it short of manually resizing) and will likely
        # keep growing. A plain tk.Frame doesn't scroll, so anything
        # added past the visible height just silently becomes
        # unreachable - fixed once, properly, with a scrollable
        # container, rather than guessing a taller fixed size that could
        # just as easily run out again later.
        canvas = tk.Canvas(self, bg=BG_WHITE, highlightthickness=0)
        scrollbar = tk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self.inner = tk.Frame(canvas, bg=BG_WHITE)
        self.inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Mouse-wheel scrolling only while the pointer is actually over
        # this tab's canvas - bind_all is global, so it's bound on
        # <Enter> and unbound on <Leave> to avoid this tab's scroll
        # wheel hijacking every other tab too.
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_mousewheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

        self.build_ui()
        self.refresh_status()

    def build_ui(self):
        instructions = tk.Label(
            self.inner,
            text=(
                "One-time setup. Paste in the Odoo API key given to you (from Odoo's "
                "own Account Security > API Keys screen) and click Save.\n\n"
                "The key is saved privately on this computer only - it is never sent "
                "anywhere except directly to Odoo when this tool runs, and you will "
                "not need to do this again on this computer unless the key changes."
            ),
            justify="left", fg="#333333", font=("Segoe UI", 10), wraplength=740,
        )
        instructions.pack(anchor="w", padx=16, pady=(12, 12))

        key_frame = tk.LabelFrame(self.inner, text="Odoo API Key", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        key_frame.pack(fill="x", padx=16, pady=8)

        self.key_var = tk.StringVar()
        self.key_entry = tk.Entry(key_frame, textvariable=self.key_var, width=50, show="*", font=("Consolas", 10))
        self.key_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))

        tk.Checkbutton(key_frame, text="Show", variable=self.show_key, command=self.toggle_show).pack(side="left")

        btn_frame = tk.Frame(self.inner)
        btn_frame.pack(fill="x", padx=16, pady=8)
        tk.Button(
            btn_frame, text="Save  ▶", command=self.on_save,
            bg=BRAND_GREEN, fg="white", activebackground=BRAND_GREEN_DARK, activeforeground="white", font=("Segoe UI", 12, "bold"), height=2, width=14,
        ).pack(side="left")
        tk.Button(btn_frame, text="Clear saved key", command=self.on_clear).pack(side="left", padx=(10, 0))

        self.status_var = tk.StringVar(value="")
        tk.Label(self.inner, textvariable=self.status_var, font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=16, pady=(16, 0))

        # --- Zoho (optional - only needed for Tab 3's live GST lookup) ---
        # No manual entry fields here on purpose - connecting Zoho is a
        # one-time technical step done via zoho_get_refresh_token.py (or
        # by copying another computer's config.json), never something
        # done through this GUI. This tab only shows whether it's
        # connected, so anyone can tell at a glance without needing to
        # know how the connection was made.
        zoho_instructions = tk.Label(
            self.inner,
            text=(
                "Zoho connection status (for Tab 3's live GST lookup). To connect "
                "or reconnect, run zoho_get_refresh_token.py from a terminal - not "
                "something to do from this screen. See README.txt."
            ),
            justify="left", fg="#333333", font=("Segoe UI", 10), wraplength=740,
        )
        zoho_instructions.pack(anchor="w", padx=16, pady=(20, 8))

        self.zoho_status_var = tk.StringVar(value="")
        tk.Label(self.inner, textvariable=self.zoho_status_var, font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=16, pady=(0, 8))

        tk.Button(self.inner, text="Clear saved Zoho connection", command=self.on_clear_zoho).pack(anchor="w", padx=16, pady=(0, 16))

        # --- Output folder (where every tab's generated files go) ---
        tk.Label(
            self.inner,
            text=(
                "Where output files are saved. Every tab creates a dated "
                "subfolder here for each run (e.g. "
                "\"Automation_Outputs_Run_2026-08-07_to_2026-08-20\") and writes "
                "its file(s) into it. Leave unset to save next to this program "
                "(the default)."
            ),
            justify="left", fg="#333333", font=("Segoe UI", 10), wraplength=740,
        ).pack(anchor="w", padx=16, pady=(0, 8))

        output_frame = tk.LabelFrame(self.inner, text="Output Folder", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        output_frame.pack(fill="x", padx=16, pady=8)
        self.output_dir_var = tk.StringVar(value=self.settings.get("output_base_dir", "") or f"(default: {app_dir()})")
        tk.Entry(output_frame, textvariable=self.output_dir_var, state="readonly", width=70).pack(side="left", fill="x", expand=True, padx=(0, 10))
        tk.Button(output_frame, text="Browse...", command=self.on_browse_output_dir).pack(side="left")
        tk.Button(self.inner, text="Reset to default", command=self.on_reset_output_dir).pack(anchor="w", padx=16, pady=(4, 16))

    def toggle_show(self):
        self.key_entry.config(show="" if self.show_key.get() else "*")

    def refresh_status(self):
        if gc.has_saved_api_key():
            self.status_var.set("✓ An API key is already saved on this computer.")
        else:
            self.status_var.set("No API key saved yet - paste one in above and click Save.")
        creds = zc.load_credentials()
        if creds:
            self.zoho_status_var.set(f"✓ Connected to Zoho: {creds['org_name'] or creds['org_id']}")
        else:
            self.zoho_status_var.set("Zoho not connected - Tab 3 will fall back to a vendor export file for GST.")

    def on_save(self):
        key = self.key_var.get().strip()
        if not key:
            messagebox.showwarning(APP_TITLE, "Please paste in the API key first.")
            return
        gc.save_api_key(key)
        self.key_var.set("")
        self.refresh_status()
        messagebox.showinfo(APP_TITLE, "Saved. You can now use the other tabs.")
        if self.on_key_saved:
            self.on_key_saved()

    def on_clear(self):
        if not gc.has_saved_api_key():
            return
        if messagebox.askyesno(APP_TITLE, "Remove the saved API key from this computer?"):
            gc.clear_saved_api_key()
            self.refresh_status()

    def on_clear_zoho(self):
        if not zc.has_saved_credentials():
            return
        if messagebox.askyesno(APP_TITLE, "Remove the saved Zoho connection from this computer?"):
            zc.clear_saved_credentials()
            self.refresh_status()

    def on_browse_output_dir(self):
        path = filedialog.askdirectory(title="Select the folder where output files should be saved")
        if path:
            self.settings["output_base_dir"] = path
            save_settings(self.settings)
            self.output_dir_var.set(path)

    def on_reset_output_dir(self):
        self.settings.pop("output_base_dir", None)
        save_settings(self.settings)
        self.output_dir_var.set(f"(default: {app_dir()})")


class PullGrnTab(DateRangeTab):
    TAB_TITLE = "  Pull GRN Data  "
    INSTRUCTIONS = (
        "Pulls Receipts data live from Odoo for a date range - the same data "
        "as doc 1's manual 'Export the GRN Report' step, just without opening "
        "Odoo yourself. Produces a file in the same format used everywhere "
        "else in this project (Date of Transfer, Reference, Source Document, "
        "Contact) - ready to use as the Purchase Converter Tool's GRN input."
    )
    RUN_BUTTON_TEXT = "Pull GRN Data  ▶"

    def do_work(self, from_date, to_date, log):
        rows = gc.pull_grn(from_date, to_date, log=log)
        return rows

    def on_worker_done(self, payload):
        rows, from_date, to_date = payload
        self.run_btn.config(state="normal", text=self.RUN_BUTTON_TEXT)
        if not rows:
            self.append_result_text("\nNo rows returned - nothing to write.")
            return
        run_dir = make_run_output_dir(self.settings, f"{from_date}_to_{to_date}")
        out_path = os.path.join(run_dir, f"GRN {from_date} to {to_date}.xlsx")
        try:
            gc.write_grn_output(rows, out_path)
        except Exception as e:
            log_error(e)
            messagebox.showerror(APP_TITLE, friendly_save_error(e, out_path))
            return
        self.append_result_text(f"\nWrote {len(rows)} row(s) to:\n{out_path}\n\nOpening it now ...")
        try:
            os.startfile(out_path)
        except Exception:
            pass


class ReviewReportTab(DateRangeTab):
    TAB_TITLE = "  GRN Review Report  "
    INSTRUCTIONS = (
        "Builds the review report for doc 1 steps 6, 7, 9, 10, 11, 12 - Vendor, "
        "PO value, GRN value, receipt count, and anything flagged for a person "
        "to check (in the 'Needs Review' column) - all before anyone manually "
        "creates a Bill in Odoo (step 8 is never done by this tool)."
    )
    RUN_BUTTON_TEXT = "Build Review Report  ▶"

    def do_work(self, from_date, to_date, log):
        rows = gc.build_review_report(from_date, to_date, log=log)
        return rows

    def on_worker_done(self, payload):
        rows, from_date, to_date = payload
        self.run_btn.config(state="normal", text=self.RUN_BUTTON_TEXT)
        if not rows:
            self.append_result_text("\nNo rows to write.")
            return
        run_dir = make_run_output_dir(self.settings, f"{from_date}_to_{to_date}")
        out_path = os.path.join(run_dir, f"GRN Review Report {from_date} to {to_date}.xlsx")
        try:
            gc.write_review_output(rows, out_path)
        except Exception as e:
            log_error(e)
            messagebox.showerror(APP_TITLE, friendly_save_error(e, out_path))
            return
        flagged = sum(1 for r in rows if r[-1])
        self.append_result_text(
            f"\nWrote {len(rows)} PO(s) to:\n{out_path}\n\n"
            f"  Clean:          {len(rows) - flagged}\n"
            f"  Needs review:   {flagged}\n\nOpening it now ..."
        )
        try:
            os.startfile(out_path)
        except Exception:
            pass


class ReconciliationTab(DateRangeTab):
    TAB_TITLE = "  Purchase Reconciliation  "
    INSTRUCTIONS = (
        "Builds the doc 2 Reconcile sheet - PO/GRN/Invoice line-by-line "
        "comparison, live from Odoo, for a date range. Columns match the "
        "team's own real Reconcile workbook exactly. Vendor Inv No./Date/"
        "Qty/Price/Amt (V-Z) and Reasons/Remarks are left blank on purpose "
        "for someone to fill in against the real vendor bill - see "
        "NOTES_technical.md for why those specifically are never auto-filled."
    )
    RUN_BUTTON_TEXT = "Build Reconciliation  ▶"

    def build_ui(self):
        instructions = tk.Label(
            self, text=self.INSTRUCTIONS, justify="left", fg="#333333",
            font=("Segoe UI", 10), wraplength=740,
        )
        instructions.pack(anchor="w", padx=16, pady=(12, 12))

        date_frame = tk.LabelFrame(self, text="Date range (local calendar dates)", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        date_frame.pack(fill="x", padx=16, pady=8)

        tk.Label(date_frame, text="From:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.from_var = tk.StringVar(value=self.settings.get(f"{self.settings_key}_from", ""))
        tk.Entry(date_frame, textvariable=self.from_var, width=14).grid(row=0, column=1, padx=(0, 24))

        tk.Label(date_frame, text="To:").grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.to_var = tk.StringVar(value=self.settings.get(f"{self.settings_key}_to", ""))
        tk.Entry(date_frame, textvariable=self.to_var, width=14).grid(row=0, column=3)

        tk.Label(date_frame, text="Format: YYYY-MM-DD (e.g. 2026-07-01)", fg="#777777", font=("Segoe UI", 9)).grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(6, 0)
        )

        gst_frame = tk.LabelFrame(self, text="Vendor GST export (fallback - only used if Zoho isn't connected)", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        gst_frame.pack(fill="x", padx=16, pady=8)
        self.gst_path_var = tk.StringVar(value=self.settings.get("recon_gst_path", ""))
        tk.Entry(gst_frame, textvariable=self.gst_path_var, state="readonly", width=60).pack(side="left", fill="x", expand=True, padx=(0, 10))
        tk.Button(gst_frame, text="Browse...", command=self.on_browse_gst).pack(side="left")
        tk.Label(
            self,
            text="If Zoho is connected (Setup tab), GST is pulled live and this file is ignored. "
                 "Otherwise, the GST column is filled in by vendor name from this file. Leave "
                 "blank to skip GST entirely.",
            fg="#777777", font=("Segoe UI", 9), justify="left", wraplength=740,
        ).pack(anchor="w", padx=16)

        self.run_btn = tk.Button(
            self, text=self.RUN_BUTTON_TEXT, command=self.on_run,
            bg=BRAND_GREEN, fg="white", activebackground=BRAND_GREEN_DARK, activeforeground="white", font=("Segoe UI", 13, "bold"), height=2,
        )
        self.run_btn.pack(fill="x", padx=16, pady=16)

        result_frame = tk.LabelFrame(self, text="Result", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        result_frame.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.result_text = tk.Text(result_frame, height=14, wrap="word", state="disabled",
                                    bg=BG_WHITE, font=("Consolas", 10))
        self.result_text.pack(fill="both", expand=True)

    def on_browse_gst(self):
        path = filedialog.askopenfilename(
            title="Select the Zoho vendor export (Display Name / GSTIN columns)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            self.gst_path_var.set(path)
            self.settings["recon_gst_path"] = path
            save_settings(self.settings)

    def do_work(self, from_date, to_date, log):
        gst_lookup = None
        if zc.has_saved_credentials():
            log("Pulling vendor GST data live from Zoho ...")
            gst_lookup = zc.fetch_gst_lookup(log=log)
            log(f"  {len(gst_lookup)} vendor(s) with a GSTIN found.")
        else:
            gst_path = self.gst_path_var.get().strip()
            if gst_path:
                log(f"Reading GST lookup from: {gst_path}")
                gst_lookup = rc.load_gst_lookup(gst_path)
                log(f"  {len(gst_lookup)} vendor(s) with a GSTIN found.")
        rows = rc.build_reconciliation(from_date, to_date, gst_lookup=gst_lookup, log=log)
        return rows

    def on_worker_done(self, payload):
        rows, from_date, to_date = payload
        self.run_btn.config(state="normal", text=self.RUN_BUTTON_TEXT)
        if not rows:
            self.append_result_text("\nNo rows to write.")
            return
        run_dir = make_run_output_dir(self.settings, f"{from_date}_to_{to_date}")
        out_path = os.path.join(run_dir, f"Purchase Reconciliation {from_date} to {to_date}.xlsx")
        try:
            rc.write_reconciliation_output(rows, out_path)
        except Exception as e:
            log_error(e)
            messagebox.showerror(APP_TITLE, friendly_save_error(e, out_path))
            return
        flagged = sum(1 for r in rows if r[-1])
        gst_found = sum(1 for r in rows if r[-2])
        self.append_result_text(
            f"\nWrote {len(rows)} line(s) to:\n{out_path}\n\n"
            f"  Clean:          {len(rows) - flagged}\n"
            f"  Needs review:   {flagged}\n"
            f"  GST matched:    {gst_found}\n\nOpening it now ..."
        )
        try:
            os.startfile(out_path)
        except Exception:
            pass


class PurchaseImportTab(tk.Frame):
    """Doc 3 - two stages in one tab, matching purchase_import_core.py's
    own two-stage design (and the real workbook's own Reconcile -> Import
    -> [manual correction] -> Upload flow, traced back to doc 3 earlier):

      Stage 1: Build Import File - pulls live data (same as Tab 3, plus
        Zoho vendor-name/GST checks), filtered to non-registered
        vendors, and writes a file meant to be reviewed/corrected by a
        person before Stage 2 - see purchase_import_core.py's docstring
        for exactly what's left blank for manual correction and why.
      Stage 2: Build Zoho Upload File - reads back that (possibly
        corrected) Import file and produces the final upload-ready file,
        with rounding adjustments computed. The actual Zoho upload (doc
        3 Step 21) is never done here - a person uploads it manually
        through Zoho's own import screen, same boundary as every other
        real financial-system write in this project.

    Not a DateRangeTab subclass - Stage 2 doesn't take a date range at
    all (it just reads whatever Import file it's pointed at), so the two
    stages don't share that base class's shape."""

    TAB_TITLE = "  Purchase Import  "
    INSTRUCTIONS = (
        "Doc 3 - non-registered vendor purchases, Odoo to Zoho. Two stages: build "
        "an Import file, review/correct it by hand if needed (vendor names or SKUs "
        "flagged as unmatched, and any conversion factors your file didn't cover), "
        "then build the final Zoho-upload-ready file from it. This tool never "
        "uploads to Zoho itself - the last step is always done by a person."
    )

    def __init__(self, parent, settings):
        super().__init__(parent)
        self.settings = settings
        self.msg_queue = queue.Queue()
        self.build_ui()
        self.poll_queue()

    def build_ui(self):
        tk.Label(self, text=self.INSTRUCTIONS, justify="left", fg="#333333",
                 font=("Segoe UI", 10), wraplength=740).pack(anchor="w", padx=16, pady=(12, 12))

        # --- Stage 1 ---
        stage1_frame = tk.LabelFrame(self, text="Stage 1: Build Import File", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        stage1_frame.pack(fill="x", padx=16, pady=8)

        date_row = tk.Frame(stage1_frame)
        date_row.pack(anchor="w", fill="x")
        tk.Label(date_row, text="From:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.from_var = tk.StringVar(value=self.settings.get("import_from", ""))
        tk.Entry(date_row, textvariable=self.from_var, width=14).grid(row=0, column=1, padx=(0, 24))
        tk.Label(date_row, text="To:").grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.to_var = tk.StringVar(value=self.settings.get("import_to", ""))
        tk.Entry(date_row, textvariable=self.to_var, width=14).grid(row=0, column=3)
        tk.Label(date_row, text="Format: YYYY-MM-DD", fg="#777777", font=("Segoe UI", 9)).grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(4, 8)
        )

        tk.Label(stage1_frame, text="Conversion List file (optional - Yamuna's \"Conversion & Vendor final.xlsx\" or similar):").pack(anchor="w")
        conv_row = tk.Frame(stage1_frame)
        conv_row.pack(anchor="w", fill="x", pady=(2, 0))
        self.conv_path_var = tk.StringVar(value=self.settings.get("import_conv_path", ""))
        tk.Entry(conv_row, textvariable=self.conv_path_var, state="readonly", width=60).pack(side="left", fill="x", expand=True, padx=(0, 10))
        tk.Button(conv_row, text="Browse...", command=self.on_browse_conversion).pack(side="left")

        self.stage1_btn = tk.Button(
            stage1_frame, text="Build Import File  ▶", command=self.on_run_stage1,
            bg=BRAND_GREEN, fg="white", activebackground=BRAND_GREEN_DARK, activeforeground="white",
            font=("Segoe UI", 12, "bold"), height=2,
        )
        self.stage1_btn.pack(fill="x", pady=(10, 0))

        # --- Stage 2 ---
        stage2_frame = tk.LabelFrame(self, text="Stage 2: Build Zoho Upload File", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        stage2_frame.pack(fill="x", padx=16, pady=8)

        tk.Label(stage2_frame, text="Import file (from Stage 1, corrected by hand if needed):").pack(anchor="w")
        import_row = tk.Frame(stage2_frame)
        import_row.pack(anchor="w", fill="x", pady=(2, 0))
        self.import_path_var = tk.StringVar(value=self.settings.get("import_stage2_path", ""))
        tk.Entry(import_row, textvariable=self.import_path_var, state="readonly", width=60).pack(side="left", fill="x", expand=True, padx=(0, 10))
        tk.Button(import_row, text="Browse...", command=self.on_browse_import).pack(side="left")

        self.stage2_btn = tk.Button(
            stage2_frame, text="Build Zoho Upload File  ▶", command=self.on_run_stage2,
            bg=BRAND_GREEN, fg="white", activebackground=BRAND_GREEN_DARK, activeforeground="white",
            font=("Segoe UI", 12, "bold"), height=2,
        )
        self.stage2_btn.pack(fill="x", pady=(10, 0))

        result_frame = tk.LabelFrame(self, text="Result", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        result_frame.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.result_text = tk.Text(result_frame, height=12, wrap="word", state="disabled",
                                    bg=BG_WHITE, font=("Consolas", 10))
        self.result_text.pack(fill="both", expand=True)

    def on_browse_conversion(self):
        path = filedialog.askopenfilename(title="Select the Conversion Factors file",
                                           filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
        if path:
            self.conv_path_var.set(path)
            self.settings["import_conv_path"] = path
            save_settings(self.settings)

    def on_browse_import(self):
        path = filedialog.askopenfilename(title="Select the Import file",
                                           filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
        if path:
            self.import_path_var.set(path)
            self.settings["import_stage2_path"] = path
            save_settings(self.settings)

    def set_result_text(self, text):
        self.result_text.config(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.insert("1.0", text)
        self.result_text.config(state="disabled")

    def append_result_text(self, line):
        self.result_text.config(state="normal")
        self.result_text.insert("end", line + "\n")
        self.result_text.see("end")
        self.result_text.config(state="disabled")

    def poll_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self.append_result_text(payload)
                elif kind == "done1":
                    self.on_stage1_done(payload)
                elif kind == "done2":
                    self.on_stage2_done(payload)
                elif kind == "error1":
                    self.stage1_btn.config(state="normal", text="Build Import File  ▶")
                    messagebox.showerror(APP_TITLE, payload)
                elif kind == "error2":
                    self.stage2_btn.config(state="normal", text="Build Zoho Upload File  ▶")
                    messagebox.showerror(APP_TITLE, payload)
        except queue.Empty:
            pass
        self.after(150, self.poll_queue)

    def on_run_stage1(self):
        from_date = self.from_var.get().strip()
        to_date = self.to_var.get().strip()
        for label, value in (("From", from_date), ("To", to_date)):
            ok, msg = validate_date(value)
            if not ok:
                messagebox.showwarning(APP_TITLE, f"{label} date: {msg}")
                return

        self.settings["import_from"] = from_date
        self.settings["import_to"] = to_date
        save_settings(self.settings)

        self.stage1_btn.config(state="disabled", text="Working ...")
        self.set_result_text("")
        threading.Thread(target=self.run_stage1_worker, args=(from_date, to_date), daemon=True).start()

    def run_stage1_worker(self, from_date, to_date):
        def log(line):
            self.msg_queue.put(("log", line))
        try:
            gst_lookup = None
            if zc.has_saved_credentials():
                log("Pulling vendor GST data live from Zoho ...")
                gst_lookup = zc.fetch_gst_lookup(log=log)
            conv_path = self.conv_path_var.get().strip()
            conversion_lookup = None
            if conv_path:
                log(f"Reading conversion factors from: {conv_path}")
                conversion_lookup = pic.load_conversion_lookup(conv_path)
                log(f"  {len(conversion_lookup)} SKU(s) with a conversion factor found.")
            zoho_vendor_names = None
            if zc.has_saved_credentials():
                log("Pulling vendor names live from Zoho ...")
                zoho_vendor_names = zc.fetch_vendor_names(log=log)
            rows = pic.build_import_rows(from_date, to_date, gst_lookup=gst_lookup,
                                          conversion_lookup=conversion_lookup,
                                          zoho_vendor_names=zoho_vendor_names, log=log)
            self.msg_queue.put(("done1", (rows, from_date, to_date)))
        except (gc.OdooConnectionError, zc.ZohoConnectionError, pic.PurchaseImportError) as e:
            self.msg_queue.put(("error1", str(e)))
        except Exception as e:
            log_error(e)
            self.msg_queue.put(("error1", f"Something went wrong:\n\n{e}\n\nA detailed log was saved next to this program."))

    def on_stage1_done(self, payload):
        rows, from_date, to_date = payload
        self.stage1_btn.config(state="normal", text="Build Import File  ▶")
        if not rows:
            self.append_result_text("\nNo non-registered-vendor rows found for this period.")
            return
        run_dir = make_run_output_dir(self.settings, f"{from_date}_to_{to_date}")
        out_path = os.path.join(run_dir, f"Purchase Import {from_date} to {to_date}.xlsx")
        try:
            pic.write_import_output(rows, out_path)
        except Exception as e:
            log_error(e)
            messagebox.showerror(APP_TITLE, friendly_save_error(e, out_path))
            return
        needs_correction = sum(1 for r in rows if r[5] != "OK")
        self.append_result_text(
            f"\nWrote {len(rows)} line(s) to:\n{out_path}\n\n"
            f"  Vendor name needs manual correction: {needs_correction}\n\n"
            f"Opening it now ... review/correct it, then use it in Stage 2 below."
        )
        self.import_path_var.set(out_path)
        self.settings["import_stage2_path"] = out_path
        save_settings(self.settings)
        try:
            os.startfile(out_path)
        except Exception:
            pass

    def on_run_stage2(self):
        import_path = self.import_path_var.get().strip()
        if not import_path:
            messagebox.showwarning(APP_TITLE, "Please choose an Import file first (Stage 1's output, or Browse to one).")
            return
        self.stage2_btn.config(state="disabled", text="Working ...")
        self.set_result_text("")
        threading.Thread(target=self.run_stage2_worker, args=(import_path,), daemon=True).start()

    def run_stage2_worker(self, import_path):
        def log(line):
            self.msg_queue.put(("log", line))
        try:
            rows = pic.build_upload_rows(import_path, log=log)
            self.msg_queue.put(("done2", (rows, import_path)))
        except pic.PurchaseImportError as e:
            self.msg_queue.put(("error2", str(e)))
        except Exception as e:
            log_error(e)
            self.msg_queue.put(("error2", f"Something went wrong:\n\n{e}\n\nA detailed log was saved next to this program."))

    def on_stage2_done(self, payload):
        rows, import_path = payload
        self.stage2_btn.config(state="normal", text="Build Zoho Upload File  ▶")
        if not rows:
            self.append_result_text("\nNo rows to write.")
            return
        # Written next to the Import file it was built from, not a new
        # run folder of its own - Stage 2 has no date range of its own
        # to name a folder after, and keeping Upload alongside its
        # Import file is the more useful pairing regardless of where
        # that Import file happened to come from.
        out_path = os.path.join(os.path.dirname(import_path), "Zoho Upload.xlsx")
        try:
            pic.write_upload_output(rows, out_path)
        except Exception as e:
            log_error(e)
            messagebox.showerror(APP_TITLE, friendly_save_error(e, out_path))
            return
        zero_adj = sum(1 for r in rows if r[-1] == 0)
        self.append_result_text(
            f"\nWrote {len(rows)} line(s) to:\n{out_path}\n\n"
            f"  Zero adjustment (doc 3 Step 18 would filter these before upload): {zero_adj}\n\n"
            f"This file is ready to review, then upload into Zoho yourself through "
            f"Zoho's own import screen - this tool never uploads it for you.\n\nOpening it now ..."
        )
        try:
            os.startfile(out_path)
        except Exception:
            pass


class VerificationTab(tk.Frame):
    """Compares one of this tool's own output files against a manually-
    prepared reference file for the same tab, and writes a Verification
    Report listing what matched, what differs, what's missing, and
    what's extra. Doesn't call Odoo/Zoho at all - pure local file
    comparison - so it doesn't share DateRangeTab's threaded-network-call
    shape, but still runs the comparison itself off the main thread since
    a large real workbook (thousands of rows) can take a couple of
    seconds to read and shouldn't freeze the window."""

    TAB_TITLE = "  Verification  "
    INSTRUCTIONS = (
        "Compares one of this tool's own output files against a manually-prepared "
        "reference file for the same kind of report, and writes a Verification "
        "Report showing what matched, what differs (with both values side by "
        "side), what's missing from our output, and what's extra in it. If the "
        "reference file has several sheets that could all be the right one (e.g. "
        "a separate tab per month), you'll be asked to make the one you want "
        "unambiguous first - rename it, or hide/delete the others."
    )

    MODE_LABELS = {
        "Pull GRN Data": "pull_grn",
        "GRN Review Report": "review_report",
        "Purchase Reconciliation": "reconciliation",
        "Purchase Import - Import File (Stage 1)": "purchase_import_file",
        "Purchase Import - Zoho Upload File (Stage 2)": "purchase_import_upload",
    }

    def __init__(self, parent, settings):
        super().__init__(parent)
        self.settings = settings
        self.msg_queue = queue.Queue()
        self.build_ui()
        self.poll_queue()

    def build_ui(self):
        tk.Label(self, text=self.INSTRUCTIONS, justify="left", fg="#333333",
                 font=("Segoe UI", 10), wraplength=740).pack(anchor="w", padx=16, pady=(12, 12))

        mode_frame = tk.LabelFrame(self, text="Which report to verify", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        mode_frame.pack(fill="x", padx=16, pady=8)
        self.mode_var = tk.StringVar(value=self.settings.get("verify_mode", "Purchase Reconciliation"))
        mode_combo = ttk.Combobox(mode_frame, textvariable=self.mode_var, state="readonly",
                                   values=list(self.MODE_LABELS.keys()), width=30)
        mode_combo.pack(anchor="w")

        our_frame = tk.LabelFrame(self, text="Automation Output file", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        our_frame.pack(fill="x", padx=16, pady=8)
        self.our_path_var = tk.StringVar(value=self.settings.get("verify_our_path", ""))
        tk.Entry(our_frame, textvariable=self.our_path_var, state="readonly", width=70).pack(side="left", fill="x", expand=True, padx=(0, 10))
        tk.Button(our_frame, text="Browse...", command=lambda: self.on_browse(self.our_path_var, "verify_our_path")).pack(side="left")

        manual_frame = tk.LabelFrame(self, text="Manual Output file", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        manual_frame.pack(fill="x", padx=16, pady=8)
        self.manual_path_var = tk.StringVar(value=self.settings.get("verify_manual_path", ""))
        tk.Entry(manual_frame, textvariable=self.manual_path_var, state="readonly", width=70).pack(side="left", fill="x", expand=True, padx=(0, 10))
        tk.Button(manual_frame, text="Browse...", command=lambda: self.on_browse(self.manual_path_var, "verify_manual_path")).pack(side="left")

        self.run_btn = tk.Button(
            self, text="Run Verification  ▶", command=self.on_run,
            bg=BRAND_GREEN, fg="white", activebackground=BRAND_GREEN_DARK, activeforeground="white", font=("Segoe UI", 13, "bold"), height=2,
        )
        self.run_btn.pack(fill="x", padx=16, pady=16)

        result_frame = tk.LabelFrame(self, text="Result", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        result_frame.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.result_text = tk.Text(result_frame, height=14, wrap="word", state="disabled",
                                    bg=BG_WHITE, font=("Consolas", 10))
        self.result_text.pack(fill="both", expand=True)

    def on_browse(self, path_var, settings_key):
        path = filedialog.askopenfilename(
            title="Select an Excel file", filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            path_var.set(path)
            self.settings[settings_key] = path
            save_settings(self.settings)

    def set_result_text(self, text):
        self.result_text.config(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.insert("1.0", text)
        self.result_text.config(state="disabled")

    def append_result_text(self, line):
        self.result_text.config(state="normal")
        self.result_text.insert("end", line + "\n")
        self.result_text.see("end")
        self.result_text.config(state="disabled")

    def poll_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self.append_result_text(payload)
                elif kind == "done":
                    self.on_worker_done(payload)
                elif kind == "error":
                    self.on_worker_error(payload)
        except queue.Empty:
            pass
        self.after(150, self.poll_queue)

    def on_run(self):
        mode_label = self.mode_var.get()
        mode = self.MODE_LABELS.get(mode_label)
        our_path = self.our_path_var.get().strip()
        manual_path = self.manual_path_var.get().strip()
        if not mode:
            messagebox.showwarning(APP_TITLE, "Please choose which report to verify.")
            return
        if not our_path or not manual_path:
            messagebox.showwarning(APP_TITLE, "Please choose both files - our output and the manual reference.")
            return

        self.settings["verify_mode"] = mode_label
        save_settings(self.settings)

        self.run_btn.config(state="disabled", text="Working ...")
        self.set_result_text("")
        threading.Thread(target=self.run_worker, args=(mode, our_path, manual_path), daemon=True).start()

    def run_worker(self, mode, our_path, manual_path):
        def log(line):
            self.msg_queue.put(("log", line))
        try:
            cfg, report_rows, summary = vc.verify(mode, our_path, manual_path, log=log)
            self.msg_queue.put(("done", (cfg, report_rows, summary, our_path, manual_path)))
        except vc.VerificationError as e:
            self.msg_queue.put(("error", str(e)))
        except Exception as e:
            log_error(e)
            self.msg_queue.put(("error", f"Something went wrong:\n\n{e}\n\nA detailed log was saved next to this program."))

    def on_worker_error(self, message):
        self.run_btn.config(state="normal", text="Run Verification  ▶")
        messagebox.showerror(APP_TITLE, message)

    def on_worker_done(self, payload):
        cfg, report_rows, summary, our_path, manual_path = payload
        self.run_btn.config(state="normal", text="Run Verification  ▶")

        # No date range of its own (this tab just compares two existing
        # files), so today's date names the run folder instead.
        run_dir = make_run_output_dir(self.settings, datetime.now().strftime("%Y-%m-%d"))
        out_path = os.path.join(run_dir, f"Verification Report - {summary['mode_label']}.xlsx")
        try:
            vc.write_verification_report(cfg, report_rows, summary, out_path)
        except Exception as e:
            log_error(e)
            messagebox.showerror(APP_TITLE, friendly_save_error(e, out_path))
            return

        self.append_result_text(
            f"\nAutomation Output:      {summary['our_total']} row(s)\n"
            f"Manual Output:          {summary['manual_total']} row(s)\n"
            f"  Matched (clean):      {summary['matched_clean']}\n"
            f"  Matched (different):  {summary['matched_different']}\n"
            f"  Missing from ours:    {summary['missing']}\n"
            f"  Extra in ours:        {summary['extra']}\n\n"
            f"Wrote report to:\n{out_path}\n\nOpening it now ..."
        )
        try:
            os.startfile(out_path)
        except Exception:
            pass


class ConnectionBar(tk.Frame):
    """A small status/test-connection strip shown above the tabs - the GUI
    equivalent of the old test_connection.py script."""

    def __init__(self, parent):
        super().__init__(parent)
        self.status_var = tk.StringVar(value="Connection not tested yet.")
        tk.Label(self, textvariable=self.status_var, fg="#555555", font=("Segoe UI", 9)).pack(side="left", padx=(16, 8))
        tk.Button(self, text="Test Connection", command=self.on_test).pack(side="left")

    def on_test(self):
        self.status_var.set("Testing ...")
        self.update_idletasks()

        def worker():
            try:
                msg = gc.test_connection()
                self.status_var.set(msg)
            except gc.OdooConnectionError as e:
                self.status_var.set("Connection failed - see popup for details.")
                messagebox.showerror(APP_TITLE, str(e))
            except Exception as e:
                log_error(e)
                self.status_var.set("Connection failed - see popup for details.")
                messagebox.showerror(APP_TITLE, f"Something went wrong:\n\n{e}")

        threading.Thread(target=worker, daemon=True).start()


def main():
    root = tk.Tk()
    root.title(APP_TITLE)

    # White-and-green theme, matching the real logo colours (see
    # BRAND_GREEN's comment - sampled from the logo file, not guessed).
    # tk_setPalette sets the default background/foreground for every
    # CLASSIC tk widget (Frame, Label, LabelFrame, etc.) used throughout
    # this app in one call, rather than needing bg=... on each of the
    # dozens of individual widget constructors.
    root.tk_setPalette(background=BG_WHITE, foreground="#222222",
                        activeBackground=BRAND_GREEN, activeForeground="white")
    root.configure(bg=BG_WHITE)

    # tk_setPalette does NOT reach ttk widgets (Notebook, Combobox) -
    # they use a separate style system. Windows' native ttk themes
    # ("vista"/"winnative") largely ignore custom colour overrides for
    # tab backgrounds regardless of what's configured, so "clam" is used
    # here instead - the standard, most reliably colour-customizable
    # cross-platform ttk theme. Not visually confirmed by us (no way to
    # screenshot a native window from this session) - check this
    # actually looks right and flag it if "clam" makes anything else look
    # noticeably different from the rest of Windows' native styling.
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure("TNotebook", background=BG_WHITE, borderwidth=0)
    style.configure("TNotebook.Tab", background=BG_WHITE, foreground="#333333", padding=(12, 6))
    style.map("TNotebook.Tab",
              background=[("selected", BRAND_GREEN)],
              foreground=[("selected", "white")])
    style.configure("TCombobox", fieldbackground=BG_WHITE, background=BG_WHITE)

    try:
        # This is the window's own titlebar/taskbar icon at runtime - a
        # DIFFERENT thing from PyInstaller's --icon flag, which only sets
        # the icon Explorer shows for the .exe FILE itself. Without this,
        # every tkinter window shows Tk's default icon (the small
        # feather/quill) regardless of what --icon was set to - confirmed
        # by the user seeing exactly that after the exe was rebuilt with
        # the logo. Wrapped in try/except since a missing/bad icon file
        # should never crash the app over a cosmetic detail.
        root.iconbitmap(resource_path("bhoomi_icon.ico"))
    except Exception:
        pass
    root.geometry("820x680")
    root.minsize(760, 600)

    settings = load_settings()

    header = tk.Frame(root)
    header.pack(anchor="w", padx=16, pady=(16, 0))
    try:
        # tk.PhotoImage MUST be kept referenced somewhere that outlives
        # this function call (root.logo_img below) - tkinter doesn't hold
        # its own strong reference, so without this the image gets
        # garbage-collected and silently disappears from the label a
        # moment after being shown. Classic tkinter gotcha, confirmed by
        # testing rather than assumed.
        root.logo_img = tk.PhotoImage(file=resource_path("bhoomi_logo.png"))
        tk.Label(header, image=root.logo_img).pack(side="left", padx=(0, 10))
    except Exception:
        pass
    tk.Label(header, text=APP_TITLE, font=("Segoe UI", 16, "bold")).pack(side="left")

    ConnectionBar(root).pack(fill="x", pady=(4, 0))

    notebook = ttk.Notebook(root)
    notebook.pack(fill="both", expand=True, padx=8, pady=8)

    def go_to_pull_tab():
        notebook.select(1)

    setup_tab = SetupTab(notebook, settings, on_key_saved=go_to_pull_tab)
    pull_tab = PullGrnTab(notebook, settings, "pull")
    review_tab = ReviewReportTab(notebook, settings, "review")
    recon_tab = ReconciliationTab(notebook, settings, "recon")
    import_tab = PurchaseImportTab(notebook, settings)
    verify_tab = VerificationTab(notebook, settings)
    notebook.add(setup_tab, text="  Setup  ")
    notebook.add(pull_tab, text=pull_tab.TAB_TITLE)
    notebook.add(review_tab, text=review_tab.TAB_TITLE)
    notebook.add(recon_tab, text=recon_tab.TAB_TITLE)
    notebook.add(import_tab, text=import_tab.TAB_TITLE)
    notebook.add(verify_tab, text=verify_tab.TAB_TITLE)

    if not gc.has_saved_api_key():
        notebook.select(0)  # start on Setup if nothing's configured yet

    root.mainloop()


if __name__ == "__main__":
    main()
