import pandas as pd
import json
import os
import datetime

# -------- Step 1: Input file --------
input_file = "./smartCommute_06_10_2025 (1).xlsx"

if not os.path.exists(input_file):
    raise FileNotFoundError(f"File not found: {input_file}")

# -------- Step 2: Read Excel (all sheets) --------
excel_data = pd.read_excel(input_file, sheet_name=None)

# -------- Step 3: Universal cleaner for JSON --------
def clean_value(val):
    if pd.isna(val):
        return None
    # Handle Timestamps and timedeltas
    if isinstance(val, (pd.Timestamp, pd.Timedelta)):
        return str(val)
    # Handle Python datetime and time objects
    if isinstance(val, (datetime.datetime, datetime.date, datetime.time)):
        return val.isoformat()  # e.g. "2025-10-06T00:00:00" or "23:00:00"
    # Handle anything else (NumPy, etc.)
    return val.item() if hasattr(val, "item") else val

# -------- Step 4: Convert each sheet --------
excel_dict = {}
for sheet_name, df in excel_data.items():
    # Use DataFrame.map instead of deprecated applymap
    df = df.map(clean_value)
    excel_dict[sheet_name] = df.to_dict(orient="records")

# -------- Step 5: Dump to JSON --------
json_output = json.dumps(excel_dict, indent=4, ensure_ascii=False)

output_file = input_file.replace(".xlsx", ".json")
with open(output_file, "w", encoding="utf-8") as f:
    f.write(json_output)

print(f"✅ Excel successfully converted to JSON: {output_file}")
