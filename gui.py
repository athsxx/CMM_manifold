"""
Godrej Aerospace - CMM Report Automation Launcher
─────────────────────────────────────────────────────────────────────────────
Entry point to launch the Python Tkinter desktop GUI.
"""
import sys
import os

app_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "python-app")
if app_dir not in sys.path:
    sys.path.insert(0, app_dir)

from gui_app import CMMAutomationApp

if __name__ == "__main__":
    app = CMMAutomationApp()
    app.mainloop()
