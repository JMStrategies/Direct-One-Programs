import pandas as pd
import glob
import os
import shutil
from datetime import datetime

# --- CONFIGURATION ---
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_FOLDER = os.path.join(SCRIPT_DIR, 'Report Merger')
ARCHIVE_FOLDER_NAME = 'Archive'
DATE_COLUMN_INDEX = 0 
# ---------------------

def merge_excel_files():
    print("--- DIAGNOSTIC MODE ---")
    print(f"1. Script is running from:   {SCRIPT_DIR}")
    print(f"2. Looking for data in:      {INPUT_FOLDER}")
    
    # CHECK 1: Does the folder exist?
    if not os.path.exists(INPUT_FOLDER):
        print(f"❌ ERROR: The folder '{INPUT_FOLDER}' does not exist.")
        print("   Please check the spelling of 'Report Merger' exactly.")
        input("Press Enter to exit...")
        return

    # CHECK 2: What files are actually in there?
    print("--- FILES FOUND IN FOLDER ---")
    all_files_in_folder = os.listdir(INPUT_FOLDER)
    if not all_files_in_folder:
        print("[The folder is empty]")
    else:
        for f in all_files_in_folder:
            print(f"   - {f}")
    print("-----------------------------")

    user_input = input("Enter the file name text to merge (e.g. 'Invoice'): ").strip()
    
    if not user_input:
        print("Input empty. Exiting.")
        return

    # Make search case-insensitive by converting everything to lowercase for checking
    # We filter the list manually instead of using glob to be safer
    matching_files = []
    for fname in all_files_in_folder:
        if user_input.lower() in fname.lower() and fname.endswith(('.xlsx', '.xls')):
            if not fname.startswith('~$'): # Ignore temp files
                full_path = os.path.join(INPUT_FOLDER, fname)
                matching_files.append(full_path)

    if not matching_files:
        print(f"❌ No Excel files matched '{user_input}' (Checked case-insensitive).")
        input("Press Enter to exit...")
        return

    print(f"✅ Found {len(matching_files)} matching files. Proceeding to merge...")

    all_data_frames = []
    successful_files = []
    reference_headers = None 

    for file in matching_files:
        try:
            df = pd.read_excel(file)
            
            # Strict Header Check
            current_headers = list(df.columns)
            
            if reference_headers is None:
                reference_headers = current_headers
            else:
                if current_headers != reference_headers:
                    print(f"⚠️ SKIPPING {os.path.basename(file)}: Headers mismatch!")
                    continue 

            all_data_frames.append(df)
            successful_files.append(file)
            print(f"Loaded: {os.path.basename(file)}")

        except Exception as e:
            print(f"Error reading {file}: {e}")

    if all_data_frames:
        combined_df = pd.concat(all_data_frames, ignore_index=True)

        date_col_name = combined_df.columns[DATE_COLUMN_INDEX]
        combined_df[date_col_name] = pd.to_datetime(combined_df[date_col_name], errors='coerce')
        combined_df = combined_df.sort_values(by=date_col_name)

        timestamp = datetime.now().strftime("%Y-%m-%d")
        safe_name = user_input.replace(" ", "_")
        output_filename = f"Merged_{safe_name}_{timestamp}.xlsx"
        output_path = os.path.join(SCRIPT_DIR, output_filename)

        combined_df.to_excel(output_path, index=False)
        print(f"✅ SUCCESS! File saved at: {output_path}")
        
        # Archive
        archive_dir = os.path.join(INPUT_FOLDER, ARCHIVE_FOLDER_NAME)
        if not os.path.exists(archive_dir):
            os.makedirs(archive_dir)

        for file in successful_files:
            try:
                shutil.move(file, archive_dir)
            except Exception as e:
                print(f"Archive Error: {e}")
    else:
        print("No data merged.")

    input("Press Enter to close...")

if __name__ == "__main__":
    merge_excel_files()