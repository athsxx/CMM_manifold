import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import shutil
import threading
from cmm_processor import compile_cmm_files, map_measurements_to_fair
from database import get_all_serials


# ── Colour palette ──────────────────────────────────────────────────
# Inspired by industrial metrology software (Zeiss Calypso / PC-DMIS)
BG           = "#F0F1F3"   # main background – warm light gray
SURFACE      = "#FFFFFF"   # card / panel surface
BORDER       = "#D2D5DA"   # subtle card border
TEXT_PRIMARY  = "#1E2328"   # almost-black body text
TEXT_SECONDARY = "#6B7280"  # muted labels
ACCENT       = "#1D5FA6"   # steel-blue brand accent
ACCENT_HOVER = "#174A83"
GREEN        = "#1A7D45"   # success / go
GREEN_HOVER  = "#156636"
RED_SOFT     = "#C0392B"   # errors
LOG_BG       = "#FAFBFC"   # log pane background
SIDEBAR_BG   = "#E6E8EB"   # sidebar background

FONT         = "Helvetica"
MONO         = "Menlo" if os.name != "nt" else "Consolas"


class CMMApp:
    """CMM Manifold Automator – main application window."""

    def __init__(self, root):
        self.root = root
        self.root.title("CMM Manifold Automator")
        self.root.geometry("960x620")
        self.root.configure(bg=BG)
        self.root.resizable(False, False)

        # ── state ──
        self.cmm_files = []
        self.template_path = ""
        self.db_path = "cmm_database.db"

        self._setup_styles()
        self._build_ui()
        self._log("Ready.")

    # ────────────────────────────────────────────────────────────────
    # Styling
    # ────────────────────────────────────────────────────────────────
    def _setup_styles(self):
        s = ttk.Style()
        s.theme_use("default")

        # Combobox
        s.configure(
            "Instrument.TCombobox",
            fieldbackground=SURFACE,
            background=SURFACE,
            foreground=TEXT_PRIMARY,
            arrowcolor=TEXT_SECONDARY,
            borderwidth=1,
            relief="solid",
        )
        s.map(
            "Instrument.TCombobox",
            fieldbackground=[("readonly", SURFACE)],
            foreground=[("readonly", TEXT_PRIMARY)],
        )

    # ────────────────────────────────────────────────────────────────
    # UI construction
    # ────────────────────────────────────────────────────────────────
    def _build_ui(self):
        # ── sidebar ──
        sidebar = tk.Frame(self.root, bg=SIDEBAR_BG, width=210)
        sidebar.pack(fill="y", side="left")
        sidebar.pack_propagate(False)

        # App title
        tk.Label(
            sidebar, text="CMM Manifold", fg=ACCENT, bg=SIDEBAR_BG,
            font=(FONT, 13, "bold"), anchor="w",
        ).pack(anchor="w", padx=16, pady=(24, 0))
        tk.Label(
            sidebar, text="Automator", fg=TEXT_PRIMARY, bg=SIDEBAR_BG,
            font=(FONT, 13, "bold"), anchor="w",
        ).pack(anchor="w", padx=16, pady=(0, 2))
        tk.Label(
            sidebar, text="v2.0", fg=TEXT_SECONDARY, bg=SIDEBAR_BG,
            font=(FONT, 9), anchor="w",
        ).pack(anchor="w", padx=16, pady=(0, 24))

        # Divider
        tk.Frame(sidebar, bg=BORDER, height=1).pack(fill="x", padx=16, pady=(0, 16))

        # How-to
        tk.Label(
            sidebar, text="Quick Start", fg=TEXT_PRIMARY, bg=SIDEBAR_BG,
            font=(FONT, 10, "bold"), anchor="w",
        ).pack(anchor="w", padx=16, pady=(0, 8))

        steps = [
            "1.  Add CMM setup files",
            "2.  Select FAIR template",
            "3.  Pick instrument",
            "4.  Click Generate",
        ]
        for step in steps:
            tk.Label(
                sidebar, text=step, fg=TEXT_SECONDARY, bg=SIDEBAR_BG,
                font=(FONT, 9), anchor="w", justify="left",
            ).pack(anchor="w", padx=16, pady=2)

        # ── main workspace ──
        workspace = tk.Frame(self.root, bg=BG)
        workspace.pack(fill="both", expand=True, side="right")

        # Top row – two cards side by side
        top = tk.Frame(workspace, bg=BG)
        top.pack(fill="both", expand=True, padx=16, pady=(16, 8))

        # ── Card 1: CMM Files ──
        c1 = self._card(top)
        c1.pack(side="left", fill="both", expand=True, padx=(0, 8))

        self._section_label(c1, "Step 1 — CMM Files")

        self.btn_cmm = tk.Button(
            c1, text="Add Setup Files…", command=self.select_cmm_files,
            bg=SURFACE, fg=TEXT_PRIMARY, activebackground="#E8E9EB",
            activeforeground=TEXT_PRIMARY,
            font=(FONT, 10), relief="solid", bd=1, highlightthickness=0,
            cursor="hand2", padx=12, pady=6,
        )
        self.btn_cmm.pack(fill="x", pady=(0, 8))

        # file list
        list_frame = tk.Frame(c1, bg=SURFACE, highlightbackground=BORDER,
                              highlightthickness=1)
        list_frame.pack(fill="both", expand=True)

        sb = tk.Scrollbar(list_frame, orient="vertical")
        self.files_listbox = tk.Listbox(
            list_frame, yscrollcommand=sb.set,
            bg=SURFACE, fg=TEXT_PRIMARY, selectbackground=ACCENT,
            selectforeground="#FFFFFF", relief="flat", bd=0,
            highlightthickness=0, font=(FONT, 9), activestyle="none",
        )
        sb.config(command=self.files_listbox.yview)
        sb.pack(side="right", fill="y")
        self.files_listbox.pack(side="left", fill="both", expand=True,
                                padx=4, pady=4)

        # ── Card 2: Template + Instrument + Action ──
        c2 = self._card(top)
        c2.pack(side="right", fill="both", expand=True, padx=(8, 0))

        self._section_label(c2, "Step 2 — FAIR Template")

        self.btn_template = tk.Button(
            c2, text="Select Template…", command=self.select_template_file,
            bg=SURFACE, fg=TEXT_PRIMARY, activebackground="#E8E9EB",
            activeforeground=TEXT_PRIMARY,
            font=(FONT, 10), relief="solid", bd=1, highlightthickness=0,
            cursor="hand2", padx=12, pady=6,
        )
        self.btn_template.pack(fill="x", pady=(0, 4))

        self.lbl_template = tk.Label(
            c2, text="No template selected", fg=TEXT_SECONDARY, bg=SURFACE,
            font=(FONT, 9, "italic"), anchor="w",
        )
        self.lbl_template.pack(fill="x", pady=(0, 16))

        # Instrument
        self._section_label(c2, "Step 3 — Instrument")

        self.combo_inst = ttk.Combobox(
            c2, state="readonly", style="Instrument.TCombobox",
            font=(FONT, 10),
            values=("ASCO07", "VI", "ASGP622", "ASVC443",
                    "ASSG6676", "ASHG24", "ASRG57"),
        )
        self.combo_inst.set("ASCO07")
        self.combo_inst.pack(fill="x", pady=(0, 20))

        # Generate button
        self.btn_generate = tk.Button(
            c2, text="Generate FAIR Reports", command=self.run_automation,
            bg=GREEN, fg="#FFFFFF", activebackground=GREEN_HOVER,
            activeforeground="#FFFFFF",
            font=(FONT, 11, "bold"), relief="flat", bd=0,
            highlightthickness=0, cursor="hand2", padx=16, pady=10,
        )
        self.btn_generate.pack(fill="x", pady=(4, 0))

        # ── Bottom: Activity log ──
        log_card = self._card(workspace, height=170)
        log_card.pack(fill="x", side="bottom", padx=16, pady=(8, 16))
        log_card.pack_propagate(False)

        self._section_label(log_card, "Activity Log")

        log_scroll = tk.Scrollbar(log_card, orient="vertical")
        self.log_text = tk.Text(
            log_card, yscrollcommand=log_scroll.set,
            bg=LOG_BG, fg=TEXT_SECONDARY, relief="flat", bd=0,
            font=(MONO, 10), highlightthickness=0, wrap="word",
        )
        log_scroll.config(command=self.log_text.yview)
        log_scroll.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True, pady=(4, 0))

        # log text tags
        self.log_text.tag_config("info", foreground=TEXT_SECONDARY)
        self.log_text.tag_config("success", foreground=GREEN)
        self.log_text.tag_config("error", foreground=RED_SOFT)

    # ────────────────────────────────────────────────────────────────
    # Helper widgets
    # ────────────────────────────────────────────────────────────────
    def _card(self, parent, height=None):
        """White card panel with a thin border."""
        kw = dict(bg=SURFACE, highlightbackground=BORDER,
                  highlightthickness=1, padx=14, pady=14)
        if height:
            kw["height"] = height
        return tk.Frame(parent, **kw)

    @staticmethod
    def _section_label(parent, text):
        tk.Label(
            parent, text=text, fg=TEXT_PRIMARY, bg=SURFACE,
            font=(FONT, 10, "bold"), anchor="w",
        ).pack(anchor="w", pady=(0, 8))

    # ────────────────────────────────────────────────────────────────
    # Logging
    # ────────────────────────────────────────────────────────────────
    def _log(self, message, category="info"):
        self.log_text.config(state="normal")
        prefix = {"info": "—", "success": "✓", "error": "✗"}.get(category, "—")
        start_idx = self.log_text.index("end-1c")
        self.log_text.insert(tk.END, f" {prefix}  {message}\n")
        self.log_text.tag_add(category, start_idx, "end-1c")
        self.log_text.see(tk.END)
        self.log_text.config(state="disabled")

    # Keep the old public name working for any external callers
    def log(self, message, category="info"):
        self._log(message, category)

    # ────────────────────────────────────────────────────────────────
    # File selection
    # ────────────────────────────────────────────────────────────────
    def select_cmm_files(self):
        files = filedialog.askopenfilenames(
            title="Select CMM Excel Setup Files",
            filetypes=[("Excel Files", "*.xlsx *.xls")],
        )
        if files:
            self.cmm_files = list(files)
            self.files_listbox.delete(0, tk.END)
            for f in self.cmm_files:
                self.files_listbox.insert(tk.END, f"  {os.path.basename(f)}")
            self._log(f"Added {len(self.cmm_files)} CMM file(s).")

    def select_template_file(self):
        file = filedialog.askopenfilename(
            title="Select FAIR Template Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls")],
        )
        if file:
            self.template_path = file
            self.lbl_template.config(
                text=os.path.basename(file), fg=TEXT_PRIMARY,
                font=(FONT, 9),
            )
            self._log(f"Template: {os.path.basename(file)}")

    # ────────────────────────────────────────────────────────────────
    # Main automation
    # ────────────────────────────────────────────────────────────────
    def run_automation(self):
        """Compiles CMM files and automatically processes mapping for all serials."""
        if not self.cmm_files:
            messagebox.showerror("Missing Files", "Please add at least one CMM setup file.")
            return
        if not self.template_path:
            messagebox.showerror("Missing Template", "Please select a FAIR template file.")
            return

        inst_no = self.combo_inst.get().strip()
        if not inst_no:
            messagebox.showerror("Missing Config", "Please select or type an Instrument ID.")
            return

        def task():
            self._log("Starting automated CMM mapping…")
            try:
                # 1. Compile CMM files into SQLite database
                summary = compile_cmm_files(self.cmm_files, db_path=self.db_path)
                self._log(f"Compiled {len(summary)} setup file(s).", "success")
                for s in summary:
                    self._log(f"  {s['file']}  serial={s['serial']}  rows={s['count']}")

                # Get all unique serials from CMM files
                serials = get_all_serials(db_path=self.db_path)
                self._log(f"Serials found in data: {', '.join(serials)}")

                # 2. Determine single target serial number from selected template filename
                import re
                tpl_name = os.path.basename(self.template_path)
                match = re.search(r"GH[-_]?\s*(\d+)", tpl_name, re.IGNORECASE)
                if match:
                    target_serial = f"GH{match.group(1)}"
                else:
                    # Fallback to the first serial in database
                    target_serial = serials[0] if serials else "UNKNOWN"

                # Standardize target serial format (e.g. GH484)
                target_serial = re.sub(r"GH[-_]?\s*(\d+)", r"GH\1", target_serial, flags=re.IGNORECASE)
                self._log(f"Target Serial (from template name): {target_serial}")

                # Output folder = same folder as the template
                output_dir  = os.path.dirname(self.template_path) or "."
                tpl_stem    = os.path.splitext(os.path.basename(self.template_path))[0]

                # Check for double suffix
                if tpl_stem.endswith(f"_{target_serial}"):
                    out_name = f"{tpl_stem}_output.xlsx"
                else:
                    out_name = f"{tpl_stem}_{target_serial}_output.xlsx"

                out_path = os.path.join(output_dir, out_name)

                # 3. Create a fresh copy of the blank template and map combined measurements
                self._log(f"Generating single output file: {out_name}…")
                shutil.copy(self.template_path, out_path)

                mapped = map_measurements_to_fair(
                    template_path=out_path,
                    output_path=out_path,
                    serial_number=target_serial,
                    inst_no=inst_no,
                    db_path=self.db_path,
                )

                self._log(f"  Saved: {out_name}  ({mapped} cells filled)", "success")

                self._log(
                    f"Done – 1 report saved to:\n  {output_dir}",
                    "success",
                )
                messagebox.showinfo(
                    "Complete",
                    f"Generated 1 FAIR report for: {target_serial}\n\n"
                    f"Output file: {out_name}\n"
                    f"Output folder:\n{output_dir}",
                )

            except Exception as e:
                import traceback
                self._log(f"Error: {e}", "error")
                self._log(traceback.format_exc(), "error")
                messagebox.showerror("Error", f"An error occurred:\n{e}")

        threading.Thread(target=task, daemon=True).start()


if __name__ == "__main__":
    root = tk.Tk()
    app = CMMApp(root)
    root.mainloop()
