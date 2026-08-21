# Godrej Aerospace — CMM Report Automation

> **Shop 4B | HAL-LESA Manifold CMM Measurement Auto-Mapper & Tolerance Evaluator**

Automates the compilation of multi-setup CMM measurement Excel files into FAIR inspection report templates for HAL-LESA manifolds, preserving 100% template layout, fonts, borders, headers, and formulas while evaluating drawing tolerances with intelligent metrology rules.

---

## 🚀 Quick Start on Company PC (Windows)

### Option 1: One-Click GUI Launcher (No Build Needed)
1. Clone or download this repository:
   ```bash
   git clone https://github.com/athsxx/CMM_manifold.git
   cd CMM_manifold
   ```
2. Double-click **`run_python_app.bat`**
   *(Automatically installs `openpyxl` and launches the desktop app)*

---

### Option 2: Build Standalone `.exe` with PyInstaller
1. Double-click **`build_python_exe.bat`**
2. The standalone executable will be generated at:
   `dist\CMM_Report_Automation\CMM_Report_Automation.exe`

---

### Option 3: Run via Command Line / Terminal
```bash
# 1. Install dependencies
pip install -r python-app/requirements.txt

# 2. Launch Desktop GUI
python python-app/gui_app.py

# Or run headless verification test suite:
python python-app/test_cmm_engine.py
```

---

## 🛠️ Key Metrology & Automation Features

1. **ASCO07 Column Isolation:**
   - Populates only rows assigned to CMM inspection (`INST. NO. == 'ASCO07'`).
   - Completely leaves manual inspection rows (`VI`, `ASGP`, `ASHG`, `ASVC`, `ASRG`, etc.) untouched.
   - Preserves all headers, sub-headers, and Column J (`ASCO07`) identifiers.

2. **Style & Font Preservation:**
   - Injected measurements inherit native `Times New Roman 18pt` font and `0.000` number formatting.
   - Non-ASCO07 and merged description cells are untouched.

3. **Symmetry `(MAX - MIN) / 2` Rule:**
   - For symmetry rows (`= =`), computes:
     $$\text{Symmetry Error} = \frac{\max(|\text{values}|) - \min(|\text{values}|)}{2}$$
   - Compares the calculated symmetry error directly against the tolerance band (e.g. $0.00 \text{ to } 0.10\text{ mm}$).

4. **Multi-Row Typical (`(TYP)`) Distribution:**
   - Automatically detects merged 2-row typical dimensions and maps **Child 1 $\rightarrow$ Row 1** and **Child 2 $\rightarrow$ Row 2** instead of string concatenation.

5. **Soft Red Out-of-Tolerance Highlighting:**
   - Any measured value falling outside the upper or lower drawing tolerance is highlighted in standard soft red (`#FFFFC7CE`), preserving cell text and border styling.

---

## 📁 Repository Structure

```
CMM_manifold/
├── python-app/
│   ├── cmm_engine.py         # Core Python CMM parsing & Excel filling engine
│   ├── gui_app.py            # Desktop Tkinter GUI application
│   ├── test_cmm_engine.py    # Automated verification test suite
│   ├── requirements.txt      # Python dependencies (openpyxl, pyinstaller)
│   └── assets/               # Branding and icon assets
├── electron-app/             # Cross-platform Electron desktop app source
│   ├── main.js               # Node.js backend with low-level XML styling
│   ├── package.json
│   └── renderer/             # Dark glassmorphic frontend UI
├── HAL-LESA/                 # Sample blank template & CMM setup measurement files
├── run_python_app.bat        # 1-click Python GUI launcher for Windows
├── build_python_exe.bat      # 1-click PyInstaller Windows EXE builder
├── .gitignore
└── README.md
```

---

## 🏢 Organization
**Godrej & Boyce Mfg. Co. Ltd. — Godrej Aerospace Division**  
Shop 4B | Precision Manufacturing & Quality Assurance
