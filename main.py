# main.py
import os
import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font
import config      
import processor   

def main_loop():
    print("--- G4 Master Workbook Merger (Shipping Labels) ---")
    print(f"Script Location: {config.SCRIPT_DIR}")
    print(f"Input Folder:    {config.INPUT_FOLDER}")
    
    if not os.path.exists(config.INPUT_FOLDER):
        print(f"\n❌ CRITICAL ERROR: Input folder not found.")
        input("Press Enter to exit...")
        return

    sheets_to_save = {}

    # 1. PROCESS ALL BATCHES
    for job_keyword in config.BATCH_KEYWORDS:
        df_result = processor.process_file_batch(job_keyword)
        if df_result is not None:
            sheets_to_save[job_keyword] = df_result

            # 2. CALCULATE SPLIT SUMMARY (Invoice Only)
            if job_keyword == 'Invoice':
                print(f"   📊 Calculating Split Summary for {job_keyword}...")
                
                # Column Detection
                vendor_col = next((c for c in df_result.columns if "vendor" in c.lower()), None)
                qty_col    = next((c for c in df_result.columns if c.lower() == "total_qty"), None)
                price_col  = next((c for c in df_result.columns if "total_price" in c.lower()), None)
                rr_col     = "RR_Total"
                client_col = next((c for c in df_result.columns if "client" in c.lower()), None)

                if vendor_col and qty_col and rr_col in df_result.columns:
                    try:
                        # --- STEP A: AGGREGATE DATA ---
                        agg_rules = {qty_col: 'sum', rr_col: 'sum'}
                        if price_col: agg_rules[price_col] = 'sum'
                        if client_col:
                            agg_rules[client_col] = lambda x: ', '.join(sorted(set(str(v) for v in x if pd.notna(v) and str(v).strip() != '')))

                        master_pivot = df_result.groupby(vendor_col).agg(agg_rules).reset_index()

                        # --- NEW STEP: SHIPPING TYPE LOGIC ---
                        # Create masks for the logic
                        clean_v = master_pivot[vendor_col].astype(str).str.strip().str.upper()
                        
                        mask_pp = clean_v.str.startswith("PP")
                        mask_others = clean_v.str.startswith(("D", "PR")) # D-Group or PR-Group
                        mask_mag = clean_v.str.contains("MAG")

                        # Initialize column
                        master_pivot['shipping_type'] = ""

                        # Apply Rules (Order matters: General -> Specific -> Exception)
                        master_pivot.loc[mask_pp, 'shipping_type'] = "First Class"
                        master_pivot.loc[mask_others, 'shipping_type'] = "Click_n_ship"
                        
                        # The Exception (Overrides previous if 'MAG' is present)
                        master_pivot.loc[mask_mag, 'shipping_type'] = "Meter"
                        # -------------------------------------

                        # --- STEP B: SPLIT INTO GROUPS ---
                        clean_vendor_col = master_pivot[vendor_col].astype(str).str.strip().str.upper()

                        df_d = master_pivot[clean_vendor_col.str.startswith("D")]
                        df_pp = master_pivot[clean_vendor_col.str.startswith("PP")]
                        df_pr = master_pivot[clean_vendor_col.str.startswith("PR")]
                        df_other = master_pivot[~clean_vendor_col.str.startswith(("D", "PP", "PR"))]

                        print(f"      + Counts: D-Group={len(df_d)} | PP={len(df_pp)} | PR={len(df_pr)} | Other={len(df_other)}")

                        # --- STEP C: BUILD TABLE WITH SUBTOTALS ---
                        # Update empty_row to include the new column width
                        empty_row = pd.DataFrame([[np.nan] * len(master_pivot.columns)], columns=master_pivot.columns)
                        table_parts = []
                        
                        def add_section_with_total(df, label):
                            if not df.empty:
                                table_parts.append(df)
                                sub_row = {vendor_col: f'{label} TOTAL'}
                                sub_row[qty_col] = df[qty_col].sum()
                                sub_row[rr_col]  = df[rr_col].sum()
                                if price_col: sub_row[price_col] = df[price_col].sum()
                                # 'shipping_type' and 'client' left empty for total row
                                
                                table_parts.append(pd.DataFrame([sub_row]))
                                table_parts.append(empty_row)

                        add_section_with_total(df_d, "D GROUP")
                        add_section_with_total(df_pp, "PP GROUP")
                        add_section_with_total(df_pr, "PR GROUP")
                        add_section_with_total(df_other, "OTHER")

                        if table_parts:
                            table_parts.append(empty_row)

                        # --- STEP D: GRAND TOTAL ROW ---
                        total_row = {vendor_col: 'GRAND TOTAL'}
                        total_row[qty_col] = master_pivot[qty_col].sum()
                        total_row[rr_col]  = master_pivot[rr_col].sum()
                        if price_col: total_row[price_col] = master_pivot[price_col].sum()
                        if client_col: total_row[client_col] = "ALL CLIENTS"

                        table_parts.append(pd.DataFrame([total_row]))
                        
                        sheets_to_save['Invoice_Summary'] = pd.concat(table_parts, ignore_index=True)
                        print("      + Split Table created successfully.")

                    except Exception as e:
                        print(f"      ⚠️ Calculation Error: {e}")
                else:
                    print(f"      ⚠️ Missing columns. Need Vendor, Total_Qty, and RR_Total.")

    # 3. SAVE MASTER FILE (REORDERED & RENAMED)
    if sheets_to_save:
        print("\n==========================================")
        print("💾 SAVING MASTER FILE...")
        
        timestamp = datetime.now().strftime("%Y-%m-%d")
        output_filename = f"Merged_Master_Report_{timestamp}.xlsx"
        output_path = os.path.join(config.SCRIPT_DIR, output_filename)

        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                
                presentation_order = {
                    'Invoice_Summary': 'Invoice Summary',
                    'Invoice':         'Invoice',
                    'Daily':           'Daily Orders',
                    'Tracking':        'Shipping'
                }

                for internal_key, display_name in presentation_order.items():
                    if internal_key in sheets_to_save:
                        df = sheets_to_save[internal_key]
                        
                        # A. Write Data
                        df.to_excel(writer, sheet_name=display_name, index=False)
                        print(f"   + Added Sheet: {display_name}")

                        # B. Apply Formatting
                        ws = writer.sheets[display_name]
                        rows_to_bold = []

                        for col_idx, col_name in enumerate(df.columns):
                            excel_col_num = col_idx + 1
                            excel_letter = get_column_letter(excel_col_num)
                            
                            for row_num in range(2, len(df) + 2):
                                cell = ws.cell(row=row_num, column=excel_col_num)
                                
                                # Check for TOTAL rows to bold
                                if col_idx == 0 and pd.notna(cell.value):
                                    if "TOTAL" in str(cell.value).upper():
                                        if row_num not in rows_to_bold:
                                            rows_to_bold.append(row_num)

                                # Currency
                                if "rr_total" in str(col_name).lower() or "price" in str(col_name).lower():
                                    if pd.notna(cell.value): 
                                        cell.number_format = '$#,##0.00'
                                
                                # Wrap Text (Client)
                                if "client" in str(col_name).lower():
                                    ws.column_dimensions[excel_letter].width = 50
                                    if pd.notna(cell.value):
                                        cell.alignment = Alignment(wrap_text=True, vertical='top')

                        # Apply Bold
                        for row_num in rows_to_bold:
                            for col_idx in range(1, len(df.columns) + 1):
                                cell = ws.cell(row=row_num, column=col_idx)
                                cell.font = Font(bold=True)
                        
                        if rows_to_bold:
                            print(f"      (Bolded {len(rows_to_bold)} rows)")

            print(f"\n✅ SUCCESS! Master file created:")
            print(f"{output_path}")
        except Exception as e:
            print(f"\n❌ ERROR SAVING FILE: {e}")
            print("Check if the file is currently open in Excel!")

    else:
        print("\n⚠️  No data found in any category. No file created.")

    print("\n==========================================")
    input("Press Enter to close...")

if __name__ == "__main__":
    main_loop()