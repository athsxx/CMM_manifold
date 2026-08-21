import sys
import os
import shutil
import threading
import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import ctypes

# Import processor helper and template analyzer
from cmm_processor import compile_cmm_files, map_measurements_to_fair
from template_analyzer import analyze_template, build_config_json, is_ollama_available

def set_dpi_awareness():
    """Enable high-DPI awareness on Windows platforms using ctypes."""
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try:
                # System DPI awareness fallback
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception as e:
                print(f"Failed to configure DPI: {e}")

class CMMDIPFillerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("CMM DIP Filler")
        self.root.geometry("740x590")
        self.root.configure(bg="#F0F0F0")
        
        # State variables
        self.cmm_files = []
        self.template_path = ""
        self.output_path = ""
        self.customer_profiles = {}  # maps display_name -> config details

        self._discover_customers()
        self._configure_menu()
        self._configure_styles()
        self._build_ui()
        self.set_status("Ready")

    def _discover_customers(self):
        """Scan the customers/ directory dynamically to load profile configs, searching recursively upwards."""
        self.customer_profiles = {}
        
        # Start search directories candidates
        search_roots = [os.getcwd()]
        try:
            search_roots.append(os.path.dirname(os.path.abspath(__file__)))
        except Exception:
            pass
        if getattr(sys, 'frozen', False):
            search_roots.append(os.path.dirname(sys.executable))
            
        customers_dir = None
        for root in search_roots:
            curr = os.path.abspath(root)
            for _ in range(6):  # Walk up to 6 levels to find 'customers'
                potential = os.path.join(curr, "customers")
                if os.path.exists(potential) and os.path.isdir(potential):
                    customers_dir = potential
                    break
                parent = os.path.dirname(curr)
                if parent == curr:
                    break
                curr = parent
            if customers_dir:
                break

        if not customers_dir:
            customers_dir = "customers"

        self.customers_dir = os.path.abspath(customers_dir)

        if os.path.exists(customers_dir):
            for item in os.listdir(customers_dir):
                folder_path = os.path.join(customers_dir, item)
                if os.path.isdir(folder_path):
                    config_file = os.path.join(folder_path, "config.json")
                    if os.path.exists(config_file):
                        try:
                            with open(config_file, "r", encoding="utf-8") as f:
                                cfg = json.load(f)
                            name = cfg.get("customer_name", item.replace("_", " ").upper())
                            layout = cfg.get("layout", {})
                            serial_prefix = cfg.get("serial_prefix", "GH")
                            # Inject serial_prefix into layout for engine use
                            layout["_serial_prefix"] = serial_prefix
                            self.customer_profiles[name] = {
                                "instrument_prefix": cfg.get("instrument_prefix", "AS"),
                                "serial_prefix": serial_prefix,
                                "layout": layout,
                                "folder_path": folder_path,
                                "config_path": config_file
                            }
                        except Exception as e:
                            print(f"Error loading customer config for {item}: {e}")

        # Fallback if no profiles discovered
        if not self.customer_profiles:
            self.customer_profiles["Default"] = {
                "instrument_prefix": "AS",
                "serial_prefix": "GH",
                "layout": {"_serial_prefix": "GH"},
                "folder_path": "",
                "config_path": ""
            }

    def _configure_menu(self):
        menubar = tk.Menu(self.root)
        
        # Files Menu
        files_menu = tk.Menu(menubar, tearoff=0)
        files_menu.add_command(label="Exit", command=self.root.quit)
        menubar.add_cascade(label="Files", menu=files_menu)
        
        # About Menu
        about_menu = tk.Menu(menubar, tearoff=0)
        about_menu.add_command(label="Help / About", command=self.show_about)
        menubar.add_cascade(label="About", menu=about_menu)
        
        self.root.config(menu=menubar)

    def _configure_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        
        # Frame and Label styles
        style.configure(".", background="#F0F0F0", font=("Segoe UI", 9))
        style.configure("TLabelframe", background="#F0F0F0", borderwidth=1, relief="solid")
        style.configure("TLabelframe.Label", background="#F0F0F0", foreground="#333333", font=("Segoe UI", 9, "bold"))
        
        # Entry styling
        style.configure("TEntry", fieldbackground="#FFFFFF", foreground="#000000", borderwidth=1)
        
        # Progressbar styling
        style.configure("TProgressbar", thickness=10, troughcolor="#E0E0E0", background="#4CAF50")

    def _build_ui(self):
        # ── Header ──
        header_frame = tk.Frame(self.root, bg="#F0F0F0")
        header_frame.pack(fill=tk.X, padx=15, pady=(15, 5))

        tk.Label(
            header_frame, text="CMM Setup → DIP Template", bg="#F0F0F0", fg="#000000",
            font=("Segoe UI", 12, "bold"), anchor=tk.W
        ).pack(fill=tk.X, anchor=tk.W)

        tk.Label(
            header_frame, text="Fill inspection results from PC-DMIS setup Excel files into a DIP template.",
            bg="#F0F0F0", fg="#333333", font=("Segoe UI", 9), anchor=tk.W
        ).pack(fill=tk.X, anchor=tk.W, pady=(2, 0))

        # ── Customer Profile Selector Row ──
        cust_frame = tk.Frame(self.root, bg="#F0F0F0")
        cust_frame.pack(fill=tk.X, padx=15, pady=(5, 5))

        tk.Label(
            cust_frame, text="Customer Profile:", bg="#F0F0F0", fg="#333333",
            font=("Segoe UI", 9, "bold"), anchor=tk.W
        ).pack(side=tk.LEFT, padx=(0, 10))

        sorted_profiles = sorted(list(self.customer_profiles.keys()))
        if "HAL LESA" in sorted_profiles:
            sorted_profiles.remove("HAL LESA")
            sorted_profiles.insert(0, "HAL LESA")

        self.combo_customer = ttk.Combobox(
            cust_frame, style="Metrology.TCombobox", font=("Segoe UI", 9), state="readonly",
            values=sorted_profiles
        )
        if sorted_profiles:
            self.combo_customer.set(sorted_profiles[0])
        self.combo_customer.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.combo_customer.bind("<<ComboboxSelected>>", self.on_customer_change)

        btn_new_cust = ttk.Button(cust_frame, text="＋ New Customer", command=self.open_new_customer_dialog)
        btn_new_cust.pack(side=tk.LEFT, padx=(10, 0))

        # ── DIP Template Frame ──
        tpl_lf = ttk.LabelFrame(self.root, text="DIP template", padding=10)
        tpl_lf.pack(fill=tk.X, padx=15, pady=5)

        self.entry_template = ttk.Entry(tpl_lf, width=65)
        self.entry_template.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        btn_browse_tpl = ttk.Button(tpl_lf, text="Browse...", command=self.browse_template)
        btn_browse_tpl.pack(side=tk.RIGHT)

        # ── CMM Setup Files Frame ──
        cmm_lf = ttk.LabelFrame(self.root, text="CMM setup files", padding=10)
        cmm_lf.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        # Button row inside CMM frame
        btn_row = tk.Frame(cmm_lf, bg="#F0F0F0")
        btn_row.pack(fill=tk.X, pady=(0, 10))

        btn_add = ttk.Button(btn_row, text="Add files...", command=self.add_cmm_files)
        btn_add.pack(side=tk.LEFT, padx=(0, 5))

        btn_remove = ttk.Button(btn_row, text="Remove selected", command=self.remove_selected_cmm)
        btn_remove.pack(side=tk.LEFT, padx=5)

        btn_clear = ttk.Button(btn_row, text="Clear all", command=self.clear_all_cmm)
        btn_clear.pack(side=tk.LEFT, padx=5)

        # Queue Listbox
        list_container = tk.Frame(cmm_lf, bg="#FFFFFF", bd=1, relief="solid")
        list_container.pack(fill=tk.BOTH, expand=True)

        scroller = tk.Scrollbar(list_container, orient=tk.VERTICAL)
        self.listbox_cmm = tk.Listbox(
            list_container, yscrollcommand=scroller.set, bg="#FFFFFF", fg="#000000",
            selectbackground="#0D47A1", selectforeground="#FFFFFF", bd=0, relief=tk.FLAT,
            font=("Segoe UI", 9), highlightthickness=0
        )
        scroller.config(command=self.listbox_cmm.yview)
        scroller.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox_cmm.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2, pady=2)

        # ── Output Frame ──
        out_lf = ttk.LabelFrame(self.root, text="Output", padding=10)
        out_lf.pack(fill=tk.X, padx=15, pady=5)

        self.entry_output = ttk.Entry(out_lf, width=65)
        self.entry_output.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        btn_save_as = ttk.Button(out_lf, text="Save as...", command=self.save_output_as)
        btn_save_as.pack(side=tk.RIGHT)

        # ── Footer Control Row ──
        footer_row = tk.Frame(self.root, bg="#F0F0F0")
        footer_row.pack(fill=tk.X, padx=15, pady=(10, 5))

        self.lbl_status = tk.Label(
            footer_row, text="Ready", bg="#F0F0F0", fg="#333333",
            font=("Segoe UI", 9), anchor=tk.W
        )
        self.lbl_status.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.btn_open_folder = ttk.Button(footer_row, text="Open output folder", command=self.open_output_dir)
        self.btn_open_folder.pack(side=tk.RIGHT, padx=5)

        self.btn_generate = ttk.Button(footer_row, text="Generate DIP", command=self.generate_dip)
        self.btn_generate.pack(side=tk.RIGHT, padx=(5, 0))

        # ── Bottom Progress bar ──
        self.progress = ttk.Progressbar(self.root, mode="determinate")
        self.progress.pack(fill=tk.X, side=tk.BOTTOM, padx=15, pady=(5, 10))

    def set_status(self, text, is_error=False):
        color = "#C0392B" if is_error else "#333333"
        self.lbl_status.config(text=text, fg=color)

    def show_about(self):
        messagebox.showinfo(
            "About CMM DIP Filler",
            "CMM DIP Filler\nVersion 3.0.0\n\nFills inspection data from PC-DMIS Excel setup exports directly into target DIP worksheets, maintaining all cell formats and images exactly."
        )

    def on_customer_change(self, event):
        selected = self.combo_customer.get()
        self.set_status(f"Active Profile: {selected}")

    def browse_template(self):
        file = filedialog.askopenfilename(
            title="Select DIP Template",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if file:
            self.template_path = file
            self.entry_template.delete(0, tk.END)
            self.entry_template.insert(0, file)
            
            tpl_dir = os.path.dirname(file) or "."
            tpl_name, tpl_ext = os.path.splitext(os.path.basename(file))
            default_out = os.path.join(tpl_dir, f"{tpl_name}_filled{tpl_ext}")
            
            self.output_path = default_out
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, default_out)
            
            self.set_status(f"Loaded template: {os.path.basename(file)}")

    def add_cmm_files(self):
        files = filedialog.askopenfilenames(
            title="Select CMM Setup Files",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if files:
            for f in files:
                if f not in self.cmm_files:
                    self.cmm_files.append(f)
                    self.listbox_cmm.insert(tk.END, f)
            self.set_status(f"Added {len(files)} file(s) to queue.")

    def remove_selected_cmm(self):
        selected_indices = list(self.listbox_cmm.curselection())
        if not selected_indices:
            return
        for idx in reversed(selected_indices):
            del self.cmm_files[idx]
            self.listbox_cmm.delete(idx)
        self.set_status("Removed selected files.")

    def clear_all_cmm(self):
        self.cmm_files.clear()
        self.listbox_cmm.delete(0, tk.END)
        self.set_status("Cleared all files from queue.")

    def save_output_as(self):
        file = filedialog.asksaveasfilename(
            title="Save Output File As",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if file:
            self.output_path = file
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, file)
            self.set_status(f"Output path updated.")

    def open_output_dir(self):
        out_path = self.entry_output.get().strip()
        if not out_path:
            return
        out_dir = os.path.dirname(out_path)
        if os.path.exists(out_dir):
            if sys.platform == "win32":
                os.startfile(out_dir)
            else:
                import subprocess
                subprocess.run(["open" if sys.platform == "darwin" else "xdg-open", out_dir])
        else:
            messagebox.showerror("Error", "Output directory does not exist.")

    def generate_dip(self):
        tpl = self.entry_template.get().strip()
        out = self.entry_output.get().strip()
        customer = self.combo_customer.get()
        
        if not tpl or not os.path.exists(tpl):
            messagebox.showerror("Error", "Please select a valid DIP template file.")
            return
        if not self.cmm_files:
            messagebox.showerror("Error", "Please add at least one CMM setup file.")
            return
        if not out:
            messagebox.showerror("Error", "Please specify a valid output file path.")
            return

        # Disable main triggers during run
        self.btn_generate.config(state=tk.DISABLED)
        self.progress.config(mode="indeterminate")
        self.progress.start(10)
        self.set_status(f"Processing metrology sheets for {customer}...")

        cust_cfg = self.customer_profiles.get(customer, {"instrument_prefix": "AS"})
        inst_prefix = cust_cfg.get("instrument_prefix", "AS")
        layout = cust_cfg.get("layout", {})

        def run_thread():
            try:
                # 1. Compile inputs in-memory
                compiled_data, summaries = compile_cmm_files(self.cmm_files)
                
                # 2. Clone template to output path
                shutil.copy(tpl, out)
                
                # 3. Map measurements with config-driven layout
                mapped_count = map_measurements_to_fair(
                    template_path=out,
                    output_path=out,
                    compiled_data=compiled_data,
                    inst_no=inst_prefix,
                    layout=layout
                )
                
                self.root.after(0, lambda: self.on_success(out, mapped_count))
            except Exception as e:
                import traceback
                print(traceback.format_exc())
                self.root.after(0, lambda: self.on_failure(str(e)))

        threading.Thread(target=run_thread, daemon=True).start()

    def on_success(self, out_file, count):
        self.progress.stop()
        self.progress.config(mode="determinate", value=100)
        self.btn_generate.config(state=tk.NORMAL)
        self.set_status(f"DIP Generation successful! Mapped cells: {count}")
        messagebox.showinfo("Success", f"DIP sheet generated successfully!\n\nFilled: {count} cells.\nOutput: {os.path.basename(out_file)}")

    def on_failure(self, error_msg):
        self.progress.stop()
        self.progress.config(mode="determinate", value=0)
        self.btn_generate.config(state=tk.NORMAL)
        self.set_status("Failed to generate DIP.", is_error=True)
        messagebox.showerror("Error", f"An error occurred during sheet mapping:\n{error_msg}")

    def open_new_customer_dialog(self):
        """Open the Toplevel dialog for setting up a new customer."""
        CustomerSetupDialog(self.root, self)

import re

class CustomerSetupDialog(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("New Customer Setup")
        self.geometry("620x680")
        self.minsize(500, 550)
        self.transient(parent)
        self.grab_set()
        
        # State variables
        self.template_path = ""
        self.detected_config = None
        self.ollama_available = False
        self.ollama_models = []
        
        self.configure(bg="#F0F0F0")
        self._build_ui()
        self._check_ollama()
        
        # Center the dialog relative to parent
        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(0, x)}+{max(0, y)}")

    def _build_ui(self):
        # Main container
        main_frame = tk.Frame(self, bg="#F0F0F0")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Title/Header
        lbl_title = tk.Label(
            main_frame, text="Setup New Customer", bg="#F0F0F0", fg="#000000",
            font=("Segoe UI", 12, "bold"), anchor=tk.W
        )
        lbl_title.pack(fill=tk.X, pady=(0, 15))
        
        # 1. Customer Name Row
        name_frame = tk.Frame(main_frame, bg="#F0F0F0")
        name_frame.pack(fill=tk.X, pady=5)
        
        tk.Label(
            name_frame, text="Customer Name:", bg="#F0F0F0", fg="#333333",
            font=("Segoe UI", 9, "bold"), width=15, anchor=tk.W
        ).pack(side=tk.LEFT)
        
        self.entry_name = ttk.Entry(name_frame)
        self.entry_name.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.entry_name.bind("<KeyRelease>", self.on_name_change)
        
        # 2. Template Selection Row
        tpl_frame = tk.Frame(main_frame, bg="#F0F0F0")
        tpl_frame.pack(fill=tk.X, pady=5)
        
        tk.Label(
            tpl_frame, text="DIP Template:", bg="#F0F0F0", fg="#333333",
            font=("Segoe UI", 9, "bold"), width=15, anchor=tk.W
        ).pack(side=tk.LEFT)
        
        self.entry_template = ttk.Entry(tpl_frame, state="readonly")
        self.entry_template.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        btn_browse = ttk.Button(tpl_frame, text="Browse...", command=self.browse_template)
        btn_browse.pack(side=tk.RIGHT)
        
        # 3. Ollama Section (Tier 2)
        self.ollama_frame = ttk.LabelFrame(main_frame, text="Ollama LLM Refinement (Tier 2)", padding=10)
        self.ollama_frame.pack(fill=tk.X, pady=10)
        
        self.chk_ollama_var = tk.BooleanVar(value=False)
        self.chk_ollama = ttk.Checkbutton(
            self.ollama_frame, text="Enable Local LLM Analysis (slow but handles complex templates)",
            variable=self.chk_ollama_var, command=self.toggle_ollama
        )
        self.chk_ollama.pack(anchor=tk.W)
        
        # Model Selection sub-frame
        self.model_frame = tk.Frame(self.ollama_frame, bg="#F0F0F0")
        self.model_frame.pack(fill=tk.X, pady=(5, 0))
        
        tk.Label(
            self.model_frame, text="Ollama Model:", bg="#F0F0F0", fg="#333333",
            font=("Segoe UI", 9)
        ).pack(side=tk.LEFT, padx=(20, 5))
        
        self.combo_model = ttk.Combobox(self.model_frame, state="readonly", font=("Segoe UI", 9))
        self.combo_model.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        self.lbl_ollama_status = tk.Label(
            self.ollama_frame, text="Checking Ollama status...", bg="#F0F0F0", fg="#666666",
            font=("Segoe UI", 8, "italic")
        )
        self.lbl_ollama_status.pack(anchor=tk.W, pady=(5, 0))
        
        # 4. Detect Button
        self.btn_detect = ttk.Button(main_frame, text="Analyze & Detect Layout", command=self.detect_layout, state=tk.DISABLED)
        self.btn_detect.pack(fill=tk.X, pady=10)
        
        # Status Label
        self.lbl_status = tk.Label(
            main_frame, text="Enter customer name and select template to begin", bg="#F0F0F0", fg="#333333",
            font=("Segoe UI", 9, "bold")
        )
        self.lbl_status.pack(fill=tk.X, pady=(0, 5))
        
        # 5. Config Edit Frame
        cfg_frame = ttk.LabelFrame(main_frame, text="Generated Configuration", padding=10)
        cfg_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.txt_config = tk.Text(
            cfg_frame, height=12, bg="#FFFFFF", fg="#000000",
            font=("Courier New", 10), insertbackground="#000000", undo=True
        )
        self.txt_config.pack(fill=tk.BOTH, expand=True)
        
        # Scrollbar for Text
        scroller = ttk.Scrollbar(self.txt_config, command=self.txt_config.yview)
        self.txt_config.config(yscrollcommand=scroller.set)
        scroller.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 6. Action buttons
        btn_action_frame = tk.Frame(main_frame, bg="#F0F0F0")
        btn_action_frame.pack(fill=tk.X, pady=(15, 0))
        
        self.btn_save = ttk.Button(btn_action_frame, text="Save Customer", command=self.save_customer, state=tk.DISABLED)
        self.btn_save.pack(side=tk.RIGHT, padx=(5, 0))
        
        btn_cancel = ttk.Button(btn_action_frame, text="Cancel", command=self.destroy)
        btn_cancel.pack(side=tk.RIGHT)

    def _check_ollama(self):
        """Query Ollama server dynamically and update UI."""
        def run():
            available, models = is_ollama_available()
            self.app.root.after(0, lambda: self._update_ollama_ui(available, models))
        
        threading.Thread(target=run, daemon=True).start()

    def _update_ollama_ui(self, available, models):
        self.ollama_available = available
        self.ollama_models = models
        
        if available:
            self.lbl_ollama_status.config(
                text="🟢 Ollama connected. Models: " + ", ".join(models),
                fg="#2E7D32"
            )
            self.combo_model.config(values=models)
            
            # Auto-select default model
            default_model = "gemma3:4b"
            matching = [m for m in models if default_model in m or "gemma" in m or "llama" in m]
            if matching:
                self.combo_model.set(matching[0])
            elif models:
                self.combo_model.set(models[0])
                
            self.chk_ollama.config(state=tk.NORMAL)
            self.combo_model.config(state="readonly")
        else:
            self.lbl_ollama_status.config(
                text="🔴 Ollama not running locally (http://localhost:11434). Run: 'ollama serve'",
                fg="#C62828"
            )
            self.chk_ollama_var.set(False)
            self.chk_ollama.config(state=tk.DISABLED)
            self.combo_model.config(state=tk.DISABLED)
            self.toggle_ollama()

    def toggle_ollama(self):
        if self.chk_ollama_var.get() and self.ollama_available:
            self.model_frame.pack(fill=tk.X, pady=(5, 0))
        else:
            self.model_frame.pack_forget()

    def on_name_change(self, event):
        self._validate_inputs()

    def _validate_inputs(self):
        name = self.entry_name.get().strip()
        if name and self.template_path:
            self.btn_detect.config(state=tk.NORMAL)
        else:
            self.btn_detect.config(state=tk.DISABLED)

    def browse_template(self):
        file = filedialog.askopenfilename(
            title="Select Sample DIP Template",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if file:
            self.template_path = file
            self.entry_template.config(state=tk.NORMAL)
            self.entry_template.delete(0, tk.END)
            self.entry_template.insert(0, file)
            self.entry_template.config(state="readonly")
            self._validate_inputs()

    def detect_layout(self):
        name = self.entry_name.get().strip()
        tpl = self.template_path
        use_ollama = self.chk_ollama_var.get()
        model = self.combo_model.get()
        
        self.btn_detect.config(state=tk.DISABLED)
        self.entry_name.config(state=tk.DISABLED)
        self.lbl_status.config(text="Analyzing template structure (please wait)...", fg="#333333")
        
        def run():
            try:
                res, tier, err = analyze_template(tpl, use_ollama=use_ollama, ollama_model=model)
                self.app.root.after(0, lambda: self.on_detect_success(res, tier, err))
            except Exception as e:
                self.app.root.after(0, lambda: self.on_detect_failure(str(e)))
                
        threading.Thread(target=run, daemon=True).start()

    def on_detect_success(self, res, tier, err):
        self.btn_detect.config(state=tk.NORMAL)
        self.entry_name.config(state=tk.NORMAL)
        
        name = self.entry_name.get().strip()
        self.detected_config = build_config_json(name, res)
        
        # Display the result in JSON text box
        self.txt_config.delete("1.0", tk.END)
        self.txt_config.insert("1.0", json.dumps(self.detected_config, indent=2))
        
        if tier == "ollama":
            self.lbl_status.config(text="🟢 Analysis successful (Tier 2: Ollama LLM Refinement)", fg="#2E7D32")
        else:
            if err:
                self.lbl_status.config(text=f"🟢 Heuristic successful (Ollama fallback: {err})", fg="#2E7D32")
            else:
                self.lbl_status.config(text="🟢 Analysis successful (Tier 1: Heuristic Pattern Match)", fg="#2E7D32")
                
        self.btn_save.config(state=tk.NORMAL)

    def on_detect_failure(self, error_msg):
        self.btn_detect.config(state=tk.NORMAL)
        self.entry_name.config(state=tk.NORMAL)
        self.lbl_status.config(text=f"🔴 Analysis failed: {error_msg}", fg="#C62828")
        self.btn_save.config(state=tk.DISABLED)

    def save_customer(self):
        name = self.entry_name.get().strip()
        if not name:
            messagebox.showerror("Error", "Customer name cannot be blank.")
            return
            
        # Get and validate the JSON text content
        raw_json = self.txt_config.get("1.0", tk.END).strip()
        try:
            cfg = json.loads(raw_json)
        except Exception as e:
            messagebox.showerror("Error", f"Invalid JSON format. Please fix the layout configuration:\n{e}")
            return
            
        # Create customer slug and directories
        slug = re.sub(r'[\s\-]+', '_', name.lower().strip())
        slug = re.sub(r'[^a-z0-9_]', '', slug)
        
        if not slug:
            messagebox.showerror("Error", "Invalid customer name. Must contain alphanumeric characters.")
            return
            
        customers_dir = self.app.customers_dir
        cust_dir = os.path.join(customers_dir, slug)
        
        try:
            os.makedirs(cust_dir, exist_ok=True)
            config_file = os.path.join(cust_dir, "config.json")
            
            with open(config_file, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2)
                
            messagebox.showinfo("Success", f"Customer profile '{name}' saved successfully!")
            
            # Reload customer profiles list
            self.app._discover_customers()
            
            # Update the combobox values
            sorted_profiles = sorted(list(self.app.customer_profiles.keys()))
            if "HAL LESA" in sorted_profiles:
                sorted_profiles.remove("HAL LESA")
                sorted_profiles.insert(0, "HAL LESA")
                
            self.app.combo_customer.config(values=sorted_profiles)
            
            # Set selection to newly created customer
            display_name = cfg.get("customer_name", name.upper())
            if display_name in self.app.customer_profiles:
                self.app.combo_customer.set(display_name)
            else:
                self.app.combo_customer.set(sorted_profiles[0])
                
            self.app.on_customer_change(None)
            self.destroy()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save customer configuration:\n{e}")

def main():
    set_dpi_awareness()
    root = tk.Tk()
    app = CMMDIPFillerApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
