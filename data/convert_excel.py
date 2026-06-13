import os
import pandas as pd
import json

# Get directory of the script
script_dir = os.path.dirname(os.path.abspath(__file__))
excel_path = os.path.join(script_dir, 'cleaned_data.xlsx')
json_path = os.path.join(script_dir, 'cleaned_data_json.js')

print(f"Reading {excel_path}...")
df = pd.read_excel(excel_path)

print("Replacing NaNs with None...")
df = df.where(pd.notnull(df), None)

print("Formatting dates...")
for col in df.columns:
    if pd.api.types.is_datetime64_any_dtype(df[col]):
        df[col] = df[col].dt.strftime('%Y-%m-%d %H:%M:%S')

records = df.to_dict(orient='records')

print(f"Writing to {json_path}...")
with open(json_path, 'w', encoding='utf-8') as f:
    f.write('window.globalRawExcelData = ')
    json.dump(records, f, ensure_ascii=False)
    f.write(';')
print("Conversion completed successfully!")
