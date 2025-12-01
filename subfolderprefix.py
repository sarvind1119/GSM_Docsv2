import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog
import sys

def prefix_files_with_parent_folder(base_folder_path):
    """
    Traverses the immediate sub-folders of the base_folder_path,
    and prefixes every file in those sub-folders with the sub-folder's name.
    """
    
    target_dir = Path(base_folder_path)
    
    if not target_dir.is_dir():
        print(f"Error: '{base_folder_path}' is not a valid directory.")
        return

    print(f"\n--- Starting File Prefixing Process ---")
    print(f"Base Folder: {target_dir}")
    
    total_renamed_count = 0
    
    # Iterate through the immediate contents of the base folder
    for sub_folder_path in target_dir.iterdir():
        
        # 1. Check if the item is a directory (sub-folder)
        if sub_folder_path.is_dir():
            
            # The prefix will be the name of the sub-folder followed by an underscore
            prefix = sub_folder_path.name + "_"
            renamed_in_sub = 0
            
            print(f"\nProcessing sub-folder: {sub_folder_path.name} (Prefix: '{prefix}')")
            
            # 2. Iterate through all items inside the sub-folder
            for item_path in sub_folder_path.iterdir():
                
                # 3. Check if the item is a file
                if item_path.is_file():
                    current_name = item_path.name
                    
                    try:
                        # Skip if the file is already prefixed (optional safety check)
                        if current_name.startswith(prefix):
                            # print(f"Skipped: '{current_name}' (Already prefixed)")
                            continue
                            
                        # 4. Construct the new file name
                        new_file_name = prefix + current_name
                        
                        # 5. Construct the full new path (parent is the sub_folder_path)
                        new_path = item_path.parent / new_file_name
                        
                        # 6. Rename the file
                        item_path.rename(new_path)
                        
                        print(f"  Renamed: '{current_name}' -> '{new_file_name}'")
                        renamed_in_sub += 1
                        
                    except OSError as e:
                        print(f"  Could not rename file {current_name}: {e}")
            
            print(f"Completed: Renamed {renamed_in_sub} files in '{sub_folder_path.name}'.")
            total_renamed_count += renamed_in_sub
        
    print(f"\n--- Process Complete ---")
    print(f"Total files renamed across all sub-folders: {total_renamed_count}")


if __name__ == "__main__":
    
    # 1. Initialize the main tkinter window
    root = tk.Tk()
    
    # Optional: Try to keep the window on top for visibility
    try:
        root.attributes('-topmost', True)
    except tk.TclError:
        pass
        
    # 2. Open the directory selection dialog for the base folder (Folder A in your example)
    print("Please select the **base folder** containing all the sub-folders (A in your example) in the dialog window...")
    base_folder_str = filedialog.askdirectory(
        title="Select the Base Folder Containing Sub-Folders"
    )
    
    # 3. Destroy the root window after the dialog is used
    root.destroy()

    # 4. Check if the user selected a directory or cancelled
    if not base_folder_str:
        print("Folder selection cancelled by user. Exiting.")
        sys.exit(0)
        
    # 5. Run the main function
    prefix_files_with_parent_folder(base_folder_str)