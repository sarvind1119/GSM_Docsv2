#!/usr/bin/env python3
"""
Usage:
    python list_files_to_csv.py output.csv
    (The script will then prompt you to select the base directory.)
"""

import sys
from pathlib import Path
import csv
# Import tkinter for the file dialog
import tkinter as tk
from tkinter import filedialog

def write_file_index(base_dir: Path, out_csv_path: Path):
    """
    Traverses the base_dir and writes an index of files to the output CSV.
    """
    base_dir = base_dir.resolve()
    # Check if the selected path is a directory
    if not base_dir.is_dir():
        print(f"Error: Selected path '{base_dir}' is not a valid directory.")
        return

    with out_csv_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Folder name", "Sub-folder name", "Sub-folder 2 name", "File name", "File type", "Relative path"])
        
        # rglob("*") recursively finds all files and directories
        for p in base_dir.rglob("*"):
            if p.is_file():
                rel = p.relative_to(base_dir)
                parts = rel.parts[:-1]   # directories only
                
                # pick up to first three levels
                folder = parts[0] if len(parts) >= 1 else ""
                sub1 = parts[1] if len(parts) >= 2 else ""
                sub2 = parts[2] if len(parts) >= 3 else ""
                
                fname = p.name
                ftype = p.suffix.lower().lstrip(".")
                
                writer.writerow([folder, sub1, sub2, fname, ftype, str(rel)])

if __name__ == "__main__":
    # The script now only expects one argument: the output CSV filename
    if len(sys.argv) != 2:
        print("Usage: python list_files_to_csv.py output.csv")
        sys.exit(1)
        
    out = Path(sys.argv[1])
    
    # 1. Hide the main tkinter window
    root = tk.Tk()
    root.withdraw()
    
    # 2. Open the directory selection dialog
    print("Please select the base folder in the dialog window...")
    base_dir_str = filedialog.askdirectory(
        title="Select the Folder to Index",
        initialdir="." # Start browsing from the current directory
    )
    
    # 3. Check if the user selected a directory or cancelled
    if not base_dir_str:
        print("Folder selection cancelled by user. Exiting.")
        sys.exit(0)
        
    base = Path(base_dir_str)
    
    # 4. Run the main function
    write_file_index(base, out)
    
    # 5. Confirmation message (only if write_file_index was successful)
    if out.exists():
        print(f"\nWrote file index to: {out}")
        print(f"Size: {out.stat().st_size} bytes")