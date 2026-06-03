import os
import subprocess
import sys

def build_executable():
    print("=== Standalone Executable Build Script ===")
    
    # 1. Ensure openpyxl is packaged (it is imported dynamically by PyInstaller)
    try:
        import openpyxl
    except ImportError:
        print("Installing openpyxl dependency...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])

    # 2. Check and install PyInstaller if needed
    try:
        import PyInstaller
    except ImportError:
        print("PyInstaller not found. Installing...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
        import PyInstaller

    # 3. Formulate the PyInstaller command
    # --onefile: Packages everything into a single executable file
    # --noconsole: Hides the command line window (graphical window only)
    # --name: Specifies the output executable name
    cmd = [
        "pyinstaller",
        "--onefile",
        "--noconsole",
        "--name", "CMM_Manifold_Processor",
        "gui.py"
    ]
    
    print(f"\nRunning command: {' '.join(cmd)}")
    
    try:
        subprocess.check_call(cmd)
        print("\n==========================================")
        print("Build completed successfully!")
        print("Your standalone executable can be found in:")
        print(f" -> {os.path.join(os.getcwd(), 'dist')}")
        print("==========================================")
    except subprocess.CalledProcessError as e:
        print(f"\nBuild failed with exit code: {e.returncode}")
        sys.exit(e.returncode)

if __name__ == "__main__":
    build_executable()
