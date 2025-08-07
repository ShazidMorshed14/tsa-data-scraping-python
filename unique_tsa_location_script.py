import pandas as pd

try:
    print("Reading Excel...")

    df = pd.read_excel(
        'updated_tsa_mapping.xlsx',
        sheet_name='Outlet List',
        engine='openpyxl',
        skiprows=4
    )

    df.columns = df.columns.str.strip()  # Clean column names
    print("✅ Excel read successfully!")

    #show columns
    print("Columns in the DataFrame:",df.columns.tolist())

    # Strip and clean values
    for col in ['TSA ID 2', 'Route', 'Point', 'Region', 'Area', 'House', 'TSA Location']:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()

    # Format Route and Point to remove .0 if numeric
    def clean_number(val):
        try:
            f = float(val)
            i = int(f)
            return str(i) if f == i else str(f)
        except:
            return str(val)

    df['Route'] = df['Route'].apply(clean_number)
    df['Point'] = df['Point'].apply(clean_number)

    # Create Point-Route combo
    df['Point_Route'] = df['Point'] + '-' + df['Route']

    # Group by TSA ID 2 and aggregate
    grouped = df.groupby('TSA ID 2').agg({
        'Route': lambda x: ', '.join(sorted(set(x))),
        'Point': lambda x: ', '.join(sorted(set(x))),
        'Region': lambda x: ', '.join(sorted(set(x))),
        'Area': lambda x: ', '.join(sorted(set(x))),
        'House': lambda x: ', '.join(sorted(set(x))),
        'TSA Location': lambda x: ', '.join(sorted(set(x))),
        'Point_Route': lambda x: ', '.join(sorted(set(x)))
    }).reset_index()

    grouped.to_excel('all_locations_with_routes_unique.xlsx', index=False)
    print("✅ Done! File saved as 'users_with_routes.xlsx'")

except Exception as e:
    print("❌ An error occurred:", e)
