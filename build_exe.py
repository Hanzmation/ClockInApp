"""
Universal executable builder for Time Clock System
Works on any Python environment (regular Python, Anaconda, Miniconda, etc.)
"""

import os
import subprocess
import sys
import shutil

def check_requirements():
    """Check if all required packages are installed"""
    try:
        import tkinter
        import openpyxl
        print("✓ All required packages are available")
        return True
    except ImportError as e:
        print(f"✗ Missing required package: {e}")
        print("Please install requirements: pip install -r requirements.txt")
        return False

def install_pyinstaller():
    """Install PyInstaller if not available"""
    try:
        import PyInstaller
        print("✓ PyInstaller is available")
        return True
    except ImportError:
        print("Installing PyInstaller...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
            print("✓ PyInstaller installed successfully")
            return True
        except subprocess.CalledProcessError:
            print("✗ Failed to install PyInstaller")
            return False

def auto_detect_paths():
    """Auto-detect Python installation paths"""
    python_dir = os.path.dirname(sys.executable)
    
    paths_to_check = [
        os.path.join(python_dir, 'DLLs'),
        os.path.join(python_dir, 'Library', 'bin'),  # Conda
        os.path.join(python_dir, 'Lib'),
        os.path.join(python_dir, 'libs'),
    ]
    
    existing_paths = [path for path in paths_to_check if os.path.exists(path)]
    return existing_paths

def build_executable():
    """Build the executable with universal compatibility"""
    
    # Check prerequisites
    if not check_requirements():
        return False
    
    if not install_pyinstaller():
        return False
    
    # Auto-detect paths
    detected_paths = auto_detect_paths()
    print(f"Detected Python paths: {detected_paths}")
    
    # Build command
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--onefile",
        "--windowed",
        "--name", "TimeClockSystem",
        "--add-data", "requirements.txt;.",
        "--hidden-import", "tkinter",
        "--hidden-import", "tkinter.ttk",
        "--hidden-import", "tkinter.messagebox", 
        "--hidden-import", "tkinter.filedialog",
        "--hidden-import", "tkinter.simpledialog",
        "--hidden-import", "_tkinter",
        "--hidden-import", "openpyxl",
        "--hidden-import", "openpyxl.styles",
        "--hidden-import", "openpyxl.utils",
        "--collect-all", "tkinter",
        "--noupx",  # Disable UPX compression
    ]
    
    # Add detected paths as binaries
    for path in detected_paths:
        cmd.extend(["--add-binary", f"{path}/*;."])
    
    # Add main script
    cmd.append("ClockInOutManagementSystem.py")
    
    # Add icon if available
    if os.path.exists("icon.ico"):
        cmd.extend(["--icon=icon.ico"])
    
    try:
        print("\nBuilding executable...")
        subprocess.run(cmd, check=True)
        
        print("\n" + "="*60)
        print("🎉 BUILD SUCCESSFUL! 🎉")
        print("="*60)
        print(f"📁 Executable location: dist/TimeClockSystem.exe")
        print("✓ No Python installation required on target machines")
        print("✓ All dependencies bundled")
        print("✓ Ready for distribution!")
        
        return True
        
    except subprocess.CalledProcessError as e:
        print(f"❌ Build failed: {e}")
        return False
    except FileNotFoundError:
        print("❌ ClockInOutManagementSystem.py not found!")
        return False

if __name__ == "__main__":
    print("=" * 60)
    print("     Time Clock System - Universal Executable Builder")
    print("=" * 60)
    print("This script will create a standalone .exe file that works")
    print("on any Windows PC, even without Python installed.\n")
    
    # Change to script directory
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    
    success = build_executable()
    
    if success:
        print("\n🚀 Your executable is ready for distribution!")
        print("You can now share the .exe file with anyone.")
    else:
        print("\n💡 Build failed. Please check the error messages above.")
    
    input("\nPress Enter to exit...")
