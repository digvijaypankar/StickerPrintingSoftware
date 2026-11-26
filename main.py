"""
Entry point for Warehouse Dispatch Bulk Sticker & Label Printing Application.
Executes pre-flight dependency checks and launches the modern GUI.
"""

import sys
import os

# Ensure current project directory is in Python path
current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)


def check_dependencies():
    """Validates that necessary packages are installed before launching UI."""
    missing = []
    
    try:
        import customtkinter
    except ImportError:
        missing.append("customtkinter")

    try:
        import pyodbc
    except ImportError:
        missing.append("pyodbc")

    try:
        import barcode
    except ImportError:
        missing.append("python-barcode")

    try:
        from PIL import Image
    except ImportError:
        missing.append("pillow")

    try:
        import reportlab
    except ImportError:
        missing.append("reportlab")

    try:
        import openpyxl
    except ImportError:
        missing.append("openpyxl")

    if missing:
        print("=" * 60)
        print("ERROR: Missing Required Python Packages:")
        for pkg in missing:
            print(f"  - {pkg}")
        print("\nPlease run the following command to install dependencies:")
        print(f"pip install {' '.join(missing)}")
        print("=" * 60)
        sys.exit(1)


def main():
    check_dependencies()
    from gui import run_app
    run_app()


if __name__ == "__main__":
    main()
