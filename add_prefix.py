import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog
import sys

def prefix_filenames(directory_path, prefix_text):
    """
    Adds a specified prefix to the name of every file in the given directory.
    """
    
    target_dir = Path(directory_path)
    
    if not target_dir.is_dir():
        print(f"Error: '{directory_path}' is not a valid directory.")
        return

    print(f"\nScanning directory: {target_dir}")
    renamed_count = 0
    
    # Iterate through all items in the directory
    for item_path in target_dir.iterdir():
        # Only process files, not subdirectories
        if item_path.is_file():
            try:
                # 1. Construct the new file name
                new_file_name = prefix_text + item_path.name
                
                # 2. Construct the full new path
                new_path = item_path.parent / new_file_name
                
                # 3. Rename the file
                item_path.rename(new_path)
                
                print(f"Renamed: '{item_path.name}' -> '{new_file_name}'")
                renamed_count += 1
                
            except OSError as e:
                print(f"Could not rename file {item_path.name}: {e}")

    print(f"\n--- Done! Renamed {renamed_count} files in total using prefix '{prefix_text}'. ---")

if __name__ == "__main__":
    # 1. Ask the user for the prefix text
    prefix = input("Enter the prefix you want to add to all filenames (e.g., 'Draft_'): ")

    # 2. Initialize the main tkinter window
    root = tk.Tk()
    
    # Optional: Try to force the window to stay on top for visibility
    try:
        root.attributes('-topmost', True)
    except tk.TclError:
        # This might fail on some platforms, so we handle the error gracefully
        pass
        
    # We remove root.withdraw() to prevent the dialog from hiding behind the terminal.
    
    # 3. Open the directory selection dialog
    print("\nPlease select the **folder containing the files** in the dialog window...")
    folder_to_modify_str = filedialog.askdirectory(
        title="Select the Folder to Prefix File Names In"
    )
    
    # 4. Destroy the root window after the dialog is used
    root.destroy()
    
    # 5. Check if the user selected a directory or cancelled
    if not folder_to_modify_str:
        print("Folder selection cancelled by user. Exiting.")
        sys.exit(0)
        
    # 6. Run the main function with the selected folder and user-defined prefix
    prefix_filenames(folder_to_modify_str, prefix)