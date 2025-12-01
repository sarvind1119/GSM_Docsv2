import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog
import sys

def move_files_to_parent(base_folder_path):
    """
    Moves all files from immediate sub-folders into the main base_folder_path.
    
    If a file name conflicts with an existing file in the parent folder, 
    it adds a unique suffix to the file being moved.
    """
    
    base_dir = Path(base_folder_path)
    
    if not base_dir.is_dir():
        print(f"Error: '{base_folder_path}' is not a valid directory.")
        return

    print(f"\n--- Starting Folder Flattening Process ---")
    print(f"Target Parent Folder: {base_dir}")
    
    total_moved_count = 0
    conflict_count = 0
    
    # 1. Iterate through the immediate contents of the base folder
    for item_path in base_dir.iterdir():
        
        # 2. Only process items that are directories (sub-folders)
        if item_path.is_dir():
            sub_folder_path = item_path
            moved_in_sub = 0
            
            print(f"\nScanning sub-folder: {sub_folder_path.name}")
            
            # 3. Iterate through all items inside the sub-folder
            for file_path in sub_folder_path.iterdir():
                
                # 4. Only process files
                if file_path.is_file():
                    
                    original_name = file_path.name
                    target_path = base_dir / original_name
                    
                    # 5. Check for naming conflicts in the parent folder
                    if target_path.exists():
                        # Conflict found: Create a unique new name
                        stem = file_path.stem
                        suffix = file_path.suffix
                        
                        # Format the unique name: original_name + '_from_' + sub_folder_name + extension
                        new_file_name = f"{stem}_from_{sub_folder_path.name}{suffix}"
                        target_path = base_dir / new_file_name
                        conflict_count += 1
                        
                        print(f"  Conflict: '{original_name}' exists. Renaming to '{new_file_name}'")

                    try:
                        # 6. Move the file
                        # This works by renaming the file's path (Path.rename)
                        file_path.rename(target_path)
                        
                        if not target_path.name.endswith(original_name): # Only print if the name changed
                            print(f"  Moved: {original_name} -> {target_path.name}")
                        else:
                            print(f"  Moved: {original_name}")
                            
                        moved_in_sub += 1
                        total_moved_count += 1
                        
                    except OSError as e:
                        print(f"  Could not move file {original_name}: {e}")
            
            print(f"Completed: Moved {moved_in_sub} files from '{sub_folder_path.name}'.")
        
    print(f"\n--- Process Complete ---")
    print(f"Total files moved: {total_moved_count}")
    if conflict_count > 0:
        print(f"Note: {conflict_count} files were renamed due to naming conflicts.")


if __name__ == "__main__":
    
    # 1. Initialize the main tkinter window
    root = tk.Tk()
    
    # Optional: Try to keep the window on top for visibility
    try:
        root.attributes('-topmost', True)
    except tk.TclError:
        pass
        
    # 2. Open the directory selection dialog for the base folder
    print("Please select the **main folder** (the one containing all the sub-folders) in the dialog window...")
    base_folder_str = filedialog.askdirectory(
        title="Select the Base Folder to Flatten"
    )
    
    # 3. Destroy the root window after the dialog is used
    root.destroy()

    # 4. Check if the user selected a directory or cancelled
    if not base_folder_str:
        print("Folder selection cancelled by user. Exiting.")
        sys.exit(0)
        
    # 5. Run the main function
    move_files_to_parent(base_folder_str)