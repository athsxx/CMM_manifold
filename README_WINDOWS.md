# CMM Report Automation — Windows Build & Run Guide
## Godrej Aerospace, Shop 4B

---

## 📦 Contents of This Package

```
CMM_Report_Automation_Final/
├── CMM_Report_Automation.exe     ← PRE-BUILT: Double-click to run immediately
│
├── electron-app/                 ← Source code (to rebuild the .exe on Windows)
│   ├── package.json
│   ├── main.js
│   ├── preload.js
│   └── renderer/
│       ├── index.html
│       ├── styles/godrej.css
│       ├── vendor/xlsx.full.min.js
│       └── js/
│           ├── app.js
│           ├── cmm-parser.js
│           ├── template-filler.js
│           └── sr-matcher.js
│
├── HAL-LESA/                     ← Sample input files (CMM setups + DIP template)
└── README.md                     ← This file
```

---

## ▶️ OPTION A — Run the Pre-Built EXE (Recommended)

**No installation required.**

1. Double-click **`CMM_Report_Automation.exe`**
2. The app opens immediately.

> ✅ Works on any Windows 10 / Windows 11 PC. No Node.js, Python, or admin rights needed.

---

## 🔨 OPTION B — Build from Source on Windows

Use this if you want to rebuild the `.exe` yourself on the Windows machine.

### Step 1 — Install Node.js

Download and install **Node.js LTS** from [https://nodejs.org](https://nodejs.org)

- Choose the **Windows Installer (.msi)** — LTS version
- During install, tick **"Add to PATH"** (default)
- Restart the command prompt after installing

Verify it works:
```
node --version
npm --version
```

### Step 2 — Install Dependencies

Open **Command Prompt** (Win + R → type `cmd`) and run:

```cmd
cd "C:\path\to\CMM_Report_Automation_Final\electron-app"
npm install
```

This downloads Electron and all required build tools (~300MB, internet needed once).

### Step 3 — Build the Standalone EXE

```cmd
npm run build:portable
```

Your `.exe` will be created at:
```
electron-app\dist\CMM Report Automation 1.0.0.exe
```

### Step 4 — (Optional) Run in Development Mode

```cmd
npm start
```

---

## 📋 How to Use the App

1. **DIP Output Template** — Browse to select your `Before Anodising.xlsx` template.
2. **CMM Setup Files** — Add all PC-DMIS setup `.xlsx` files (Setup 1 + Setup 2 for each GH serial). You can drag & drop or use "Add Files".
3. **Output File** — The output path is auto-set next to your template. Change it if needed.
4. Click **Generate Report**.

### Rules:
- Only rows where **INST. NO. = ASCO07** are filled. All other rows are preserved exactly.
- Each GH serial column (GH/602, GH/603, etc.) is matched by the filename (e.g., `GH0602.xlsx → GH602`).
- If you only upload files for some serials, only those columns are filled — others are left untouched.
- SR numbers are matched by normalization: `SR NO -7-1` → `7.1`, `SR NO -1` → `1`, etc.
