import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog
import sys

def remove_prefix_from_filenames(directory_path, prefix_text):
    """
    Removes a specified prefix from the name of every file in the given directory
    if the filename starts with that prefix.
    """
    
    target_dir = Path(directory_path)
    
    if not target_dir.is_dir():
        print(f"Error: '{directory_path}' is not a valid directory.")
        return

    print(f"\nScanning directory: {target_dir}")
    removed_count = 0
    prefix_length = len(prefix_text)
    
    # Iterate through all items in the directory
    for item_path in target_dir.iterdir():
        # Only process files, not subdirectories
        if item_path.is_file():
            current_name = item_path.name
            
            # Check if the filename starts with the prefix
            if current_name.startswith(prefix_text):
                try:
                    # 1. Construct the new file name by slicing off the prefix
                    # We start slicing after the length of the prefix_text
                    new_file_name = current_name[prefix_length:]
                    
                    # 2. Construct the full new path
                    new_path = item_path.parent / new_file_name
                    
                    # 3. Rename the file
                    item_path.rename(new_path)
                    
                    print(f"Renamed: '{current_name}' -> '{new_file_name}'")
                    removed_count += 1
                    
                except OSError as e:
                    print(f"Could not rename file {current_name}: {e}")
            else:
                # Optional: print files that were skipped
                # print(f"Skipped: '{current_name}' (does not start with '{prefix_text}')")
                pass

    print(f"\n--- Done! Removed prefix '{prefix_text}' from {removed_count} files in total. ---")

if __name__ == "__main__":
    
    # 1. Ask the user for the prefix to remove
    prefix_to_remove = input("Enter the EXACT prefix you want to remove (e.g., 'test_'): ")
    
    if not prefix_to_remove:
        print("No prefix entered. Exiting.")
        sys.exit(0)

    # 2. Initialize the main tkinter window
    root = tk.Tk()
    
    # *** CHANGE 1: DO NOT WITHDRAW THE ROOT WINDOW ***
    # root.withdraw() 

    # *** CHANGE 2: Try to force the root window to stay on top and minimize it after the dialog appears
    root.attributes('-topmost', True) # Try to keep it on top
    
    # 3. Open the directory selection dialog
    print("\nPlease select the **folder containing the files** in the dialog window...")
    folder_to_modify_str = filedialog.askdirectory(
        title="Select the Folder to Remove Prefix From"
    )
    
    # 4. Destroy the root window after the dialog is closed
    root.destroy()
    
    # 5. Check if the user selected a directory or cancelled
    if not folder_to_modify_str:
        print("Folder selection cancelled by user. Exiting.")
        sys.exit(0)
        
    # 6. Run the main function
    remove_prefix_from_filenames(folder_to_modify_str, prefix_to_remove)