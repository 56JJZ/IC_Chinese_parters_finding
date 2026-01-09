import pandas as pd

# Check all source files and sheets
source_files = ['cancer and immune.xlsx', 'ribo.xlsx']
sheets = ['france', 'germany', 'italy', 'russia']

for f in source_files:
    print(f"\n=== {f} ===")
    for sheet in sheets:
        df = pd.read_excel(f, sheet_name=sheet)
        china_rows = df[df['Reprint Addresses'].str.contains('China', case=False, na=False)]
        print(f"  {sheet}: {len(china_rows)} rows with China in Reprint Addresses")

# Check filter files
print("\n=== Filter Files ===")
filter_files = ['cancer and immune_output.xlsx', 'ribo_output.xlsx']
for f in filter_files:
    print(f"\n{f}:")
    for sheet in sheets:
        df = pd.read_excel(f, sheet_name=sheet)
        print(f"  {sheet}: {len(df)} rows, Corresponding Author non-null: {df['Corresponding Author'].notna().sum()}")
