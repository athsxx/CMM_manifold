"""
CMM Report Automation - Desktop GUI (Tkinter)
─────────────────────────────────────────────────────────────────────────────
Godrej Aerospace Shop 4B | HAL-LESA CMM Inspection Automation Engine
Pure Python / Tkinter Desktop Application — works out-of-the-box on Windows/Mac.
"""

import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Ensure current dir is in sys.path
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from cmm_engine import generate_cmm_report


class CMMAutomationApp(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("Godrej Aerospace — CMM Report Automation")
        self.geometry("860x680")
        self.minsize(780, 560)
        self.configure(bg="#0F172A")

        self.template_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.cmm_file_paths = []
        self.is_processing = False

        self._apply_theme()
        self._build_ui()

    def _apply_theme(self):
        style = ttk.Style(self)
        style.theme_use("clam")

        # Configure styles
        style.configure(".", background="#0F172A", foreground="#F8FAFC", font=("Segoe UI", 10))
        style.configure("TFrame", background="#0F172A")
        style.configure("Card.TFrame", background="#1E293B", relief="flat")
        style.configure("Header.TLabel", background="#0F172A", foreground="#F8FAFC", font=("Segoe UI", 16, "bold"))
        style.configure("SubHeader.TLabel", background="#0F172A", foreground="#94A3B8", font=("Segoe UI", 10))
        style.configure("Section.TLabel", background="#1E293B", foreground="#38BDF8", font=("Segoe UI", 11, "bold"))
        style.configure("Field.TLabel", background="#1E293B", foreground="#E2E8F0", font=("Segoe UI", 9, "bold"))
        style.configure("Status.TLabel", background="#1E293B", foreground="#94A3B8", font=("Segoe UI", 9))

        style.configure("Action.TButton", background="#0284C7", foreground="#FFFFFF", font=("Segoe UI", 11, "bold"), borderwidth=0, padding=(16, 8))
        style.map("Action.TButton", background=[("active", "#0369A1"), ("disabled", "#334155")])

        style.configure("Browse.TButton", background="#334155", foreground="#F8FAFC", font=("Segoe UI", 9), borderwidth=0, padding=(10, 4))
        style.map("Browse.TButton", background=[("active", "#475569")])

    def _build_ui(self):
        # Header banner
        header_frame = ttk.Frame(self)
        header_frame.pack(fill="x", padx=24, pady=(20, 10))

        title_lbl = ttk.Label(header_frame, text="Godrej Aerospace — CMM Report Automation", style="Header.TLabel")
        title_lbl.pack(anchor="w")
        sub_lbl = ttk.Label(header_frame, text="HAL-LESA Manifold CMM Measurement Auto-Mapper & Tolerance Evaluator", style="SubHeader.TLabel")
        sub_lbl.pack(anchor="w", pady=(2, 0))

        # Main scrollable/card area
        card = ttk.Frame(self, style="Card.TFrame", padding=20)
        card.pack(fill="both", expand=True, padx=24, pady=10)

        # 1. Template Section
        t_lbl = ttk.Label(card, text="1. Blank FAIR Inspection Template (.xlsx)", style="Section.TLabel")
        t_lbl.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))

        self.t_entry = tk.Entry(card, textvariable=self.template_path, bg="#0F172A", fg="#F8FAFC", insertbackground="#38BDF8", relief="flat", font=("Segoe UI", 9))
        self.t_entry.grid(row=1, column=0, columnspan=2, sticky="ew", ipady=5, padx=(0, 10))

        t_btn = ttk.Button(card, text="Browse Template...", style="Browse.TButton", command=self._browse_template)
        t_btn.grid(row=1, column=2, sticky="e")

        # 2. CMM Setup Files Section
        c_lbl = ttk.Label(card, text="2. CMM Setup Files (.xlsx / .XLSX)", style="Section.TLabel")
        c_lbl.grid(row=2, column=0, columnspan=3, sticky="w", pady=(16, 6))

        self.cmm_summary_var = tk.StringVar(value="No CMM setup files selected yet.")
        self.cmm_summary_lbl = ttk.Label(card, textvariable=self.cmm_summary_var, style="Status.TLabel")
        self.cmm_summary_lbl.grid(row=3, column=0, columnspan=2, sticky="w")

        c_btn = ttk.Button(card, text="Select CMM Files...", style="Browse.TButton", command=self._browse_cmm_files)
        c_btn.grid(row=3, column=2, sticky="e")

        # 3. Output Path Section
        o_lbl = ttk.Label(card, text="3. Output Report Destination (.xlsx)", style="Section.TLabel")
        o_lbl.grid(row=4, column=0, columnspan=3, sticky="w", pady=(16, 6))

        self.o_entry = tk.Entry(card, textvariable=self.output_path, bg="#0F172A", fg="#F8FAFC", insertbackground="#38BDF8", relief="flat", font=("Segoe UI", 9))
        self.o_entry.grid(row=5, column=0, columnspan=2, sticky="ew", ipady=5, padx=(0, 10))

        o_btn = ttk.Button(card, text="Change Save As...", style="Browse.TButton", command=self._browse_output)
        o_btn.grid(row=5, column=2, sticky="e")

        # Process Button
        self.run_btn = ttk.Button(card, text="⚡ Generate Filled Inspection Report", style="Action.TButton", command=self._start_processing)
        self.run_btn.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(20, 12), ipady=4)

        # 4. Log Area
        l_lbl = ttk.Label(card, text="Execution Logs & Findings:", style="Field.TLabel")
        l_lbl.grid(row=7, column=0, columnspan=3, sticky="w", pady=(0, 4))

        self.log_text = tk.Text(card, bg="#0F172A", fg="#CBD5E1", relief="flat", font=("Consolas", 9), height=11)
        self.log_text.grid(row=8, column=0, columnspan=3, sticky="nsew")

        # Scrollbar for log
        scrollbar = ttk.Scrollbar(card, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=8, column=3, sticky="ns", padx=(2, 0))
        self.log_text.configure(yscrollcommand=scrollbar.set)

        card.columnconfigure(0, weight=1)
        card.rowconfigure(8, weight=1)

    def _log(self, msg):
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")

    def _browse_template(self):
        f = filedialog.askopenfilename(
            title="Select Inspection Template (.xlsx)",
            filetypes=[("Excel Workbooks", "*.xlsx"), ("All Files", "*.*")]
        )
        if f:
            self.template_path.set(f)
            # Default output path
            d, name = os.path.split(f)
            base, ext = os.path.splitext(name)
            self.output_path.set(os.path.join(d, f"{base}_FILLED{ext}"))
            self._log(f"Selected Template: {name}")

    def _browse_cmm_files(self):
        files = filedialog.askopenfilenames(
            title="Select CMM Measurement Setup Files",
            filetypes=[("Excel Files", "*.xlsx;*.XLSX"), ("All Files", "*.*")]
        )
        if files:
            self.cmm_file_paths = list(files)
            self.cmm_summary_var.set(f"✓ Selected {len(files)} CMM setup file(s)")
            self._log(f"Selected {len(files)} CMM file(s):")
            for fp in files:
                self._log(f"  • {os.path.basename(fp)}")

    def _browse_output(self):
        f = filedialog.asksaveasfilename(
            title="Save Output Report As",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if f:
            self.output_path.set(f)
            self._log(f"Output set to: {os.path.basename(f)}")

    def _start_processing(self):
        t_path = self.template_path.get().strip()
        o_path = self.output_path.get().strip()

        if not t_path or not os.path.exists(t_path):
            messagebox.showerror("Error", "Please select a valid blank template Excel file (.xlsx).")
            return

        if not self.cmm_file_paths:
            messagebox.showerror("Error", "Please select at least one CMM setup file.")
            return

        if not o_path:
            messagebox.showerror("Error", "Please specify a destination output path.")
            return

        self.run_btn.config(state="disabled")
        self.is_processing = True
        self.log_text.delete("1.0", "end")
        self._log("Starting CMM report automation processing...\n")

        thread = threading.Thread(target=self._run_engine, args=(t_path, self.cmm_file_paths, o_path))
        thread.daemon = True
        thread.start()

    def _run_engine(self, t_path, cmm_paths, o_path):
        try:
            res = generate_cmm_report(
                template_path=t_path,
                cmm_file_paths=cmm_paths,
                output_path=o_path,
                logger=self._log
            )
            self.after(0, self._on_success, res, o_path)
        except Exception as e:
            self.after(0, self._on_error, str(e))

    def _on_success(self, res, o_path):
        self.run_btn.config(state="normal")
        self.is_processing = False
        self._log("\n🎉 Process completed successfully!")
        self._log(f"Report saved to: {o_path}")

        if messagebox.askyesno("Success", f"Inspection report generated successfully!\n\nTotal ASCO07 Cells Mapped: {res.get('total_filled', 0)}\n\nWould you like to open the output file now?"):
            try:
                if sys.platform == "win32":
                    os.startfile(o_path)
                elif sys.platform == "darwin":
                    os.system(f'open "{o_path}"')
                else:
                    os.system(f'xdg-open "{o_path}"')
            except Exception as e:
                self._log(f"Note: Could not open file automatically: {e}")

    def _on_error(self, err_msg):
        self.run_btn.config(state="normal")
        self.is_processing = False
        self._log(f"\n❌ Error: {err_msg}")
        messagebox.showerror("Execution Failed", f"An error occurred during report generation:\n\n{err_msg}")


if __name__ == "__main__":
    app = CMMAutomationApp()
    app.mainloop()
