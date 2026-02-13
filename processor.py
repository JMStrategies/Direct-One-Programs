# processor.py
import pandas as pd
import glob
import os
import shutil
import config  # <--- Get settings
import utils

def process_file_batch(keyword):
    """
    Reads, merges, and archives files. 
    Applies logic: WRE (1.3 Rate), MAG (Price Adj), Truvolv (Zero Rate).
    """
    print(f"\n==========================================")
    print(f"🔄 PROCESSING SHEET: '{keyword}'")
    print(f"==========================================")

    search_pattern = f"*{keyword}*.xlsx"
    files = glob.glob(os.path.join(config.INPUT_FOLDER, search_pattern))
    files = [f for f in files if not os.path.basename(f).startswith('~$')]

    files.sort(key=os.path.getctime)

    if not files:
        print(f"   ℹ️  No files found matching '{keyword}'. Skipping sheet.")
        return None

    all_data_frames = []
    successful_files = []
    reference_headers = None 

    print(f"   Found {len(files)} files. Merging Oldest to Newest...")

    for file in files:
        try:
            header_row = utils.find_header_row(file)
            
            df = pd.read_excel(file, header=header_row)
            df = df.dropna(how='all') 

            df.columns = df.columns.astype(str).str.strip()
            df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

            current_headers = list(df.columns)
            
            if reference_headers is None:
                reference_headers = current_headers
                print(f"   ✅ Template set from: {os.path.basename(file)}")
            else:
                if current_headers != reference_headers:
                     df = df.reindex(columns=reference_headers)

            all_data_frames.append(df)
            successful_files.append(file)
            print(f"      + Merged: {os.path.basename(file)}")

        except Exception as e:
            print(f"   ❌ Error reading {file}: {e}")

    # ARCHIVE FILES
    if successful_files:
        archive_dir = os.path.join(config.INPUT_FOLDER, config.ARCHIVE_FOLDER_NAME)
        if not os.path.exists(archive_dir): os.makedirs(archive_dir)
        for file in successful_files:
            try:
                shutil.move(file, archive_dir)
            except Exception as e:
                pass

    # RETURN DATA + APPLY LOGIC
    if all_data_frames:
        combined_df = pd.concat(all_data_frames, ignore_index=True)
        
        # --- INVOICE SPECIFIC LOGIC ---
        if keyword == "Invoice":
            print("   🧮 Applying Invoice Logic (WRE / MAG / Truvolv)...")

            # 1. INITIALIZE RR COLUMNS (Standard Rate)
            combined_df['RR_letter_unit'] = config.RR_LETTER_RATE
            
            # 2. FIND COLUMNS (Case Insensitive)
            vendor_col = next((c for c in combined_df.columns if "vendor" in c.lower()), None)
            client_col = next((c for c in combined_df.columns if "client" in c.lower()), None)
            qty_col    = next((c for c in combined_df.columns if c.lower() == "total_qty"), None)
            unit_col   = next((c for c in combined_df.columns if "unit" in c.lower() and "price" in c.lower()), None)
            total_col  = next((c for c in combined_df.columns if "total_price" in c.lower()), None)

            # Convert numeric columns safely
            if qty_col:  combined_df[qty_col]  = pd.to_numeric(combined_df[qty_col], errors='coerce').fillna(0)
            if unit_col: combined_df[unit_col] = pd.to_numeric(combined_df[unit_col], errors='coerce').fillna(0)
            
            # --- RULE A: WRE LOGIC (Set Rate to 1.3) ---
            # We do this BEFORE calculating the total
            if vendor_col:
                combined_df[vendor_col] = combined_df[vendor_col].astype(str)
                wre_mask = combined_df[vendor_col].str.contains("WRE", case=False, na=False)
                
                if wre_mask.any():
                    print(f"      + Found {wre_mask.sum()} 'WRE' rows. Setting Rate to 1.3...")
                    combined_df.loc[wre_mask, 'RR_letter_unit'] = 1.3

            # 3. CALCULATE RR_TOTAL
            if qty_col:
                combined_df['RR_Total'] = combined_df['RR_letter_unit'] * combined_df[qty_col]

            # --- RULE B: MAG LOGIC (Update Unit Price) ---
            if vendor_col:
                mag_mask = combined_df[vendor_col].str.contains("MAG", case=False, na=False)
                
                if mag_mask.any():
                    print(f"      + Found {mag_mask.sum()} 'MAG' rows. Updating Price...")
                    if unit_col:
                        combined_df.loc[mag_mask, unit_col] = combined_df.loc[mag_mask, unit_col] + 0.1
                    if unit_col and qty_col and total_col:
                        combined_df.loc[mag_mask, total_col] = (
                            combined_df.loc[mag_mask, unit_col] * combined_df.loc[mag_mask, qty_col]
                        )

            # --- RULE C: TRUVOLV LOGIC (Zero out RR) ---
            if client_col:
                combined_df[client_col] = combined_df[client_col].astype(str)
                truvolv_mask = combined_df[client_col].str.contains("Truvolv", case=False, na=False)
                
                if truvolv_mask.any():
                    print(f"      + Found {truvolv_mask.sum()} 'Truvolv' rows. Zeroing RR...")
                    combined_df.loc[truvolv_mask, 'RR_letter_unit'] = 0
                    combined_df.loc[truvolv_mask, 'RR_Total'] = 0
            
        return combined_df
    else:
        return None