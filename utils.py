# utils.py
import pandas as pd
import config  # <--- Imports variables from config.py

def find_header_row(file_path):
    """
    Scans the first 10 rows for known header markers.
    """
    try:
        df_preview = pd.read_excel(file_path, header=None, nrows=10)
        for index, row in df_preview.iterrows():
            row_text = " ".join(row.astype(str).values).lower()
            
            # Use the list we defined in config.py
            for marker in config.KNOWN_HEADER_MARKERS:
                if marker.lower() in row_text:
                    return index
        return 0
    except Exception:
        return 0