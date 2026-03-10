import pandas as pd

# 1. Update this to your local .xlsx file path
file_path = r"C:\Users\lenovo\Downloads\Net State Value Added by Economic Activity (At Current Prices) (Base_ 2011-2012) (1).xlsx"

# 2. Read the raw Excel workbook
df_raw = pd.read_excel(file_path, header=None)

data = []
current_state = None
headers = None

for i in range(len(df_raw)):
    row = df_raw.iloc[i].tolist()
    
    # Identify State Name: Usually in Column B (index 1), uppercase, with Column C empty
    if pd.notna(row[1]) and isinstance(row[1], str) and row[1].isupper() and pd.isna(row[2]):
        current_state = row[1].strip()
        continue
        
    # Identify Header row: The row where Column B contains "Year"
    if pd.notna(row[1]) and str(row[1]).strip() == "Year":
        headers = [str(x).strip() if pd.notna(x) else f"Col_{j}" for j, x in enumerate(row)]
        continue
        
    # Identify Data row: Column B contains a Year string (e.g., '2024-25')
    if pd.notna(row[1]) and "-" in str(row[1]) and current_state and headers:
        year = str(row[1]).strip()
        
        # Unpivot Sector columns (starting from index 2)
        for j in range(2, len(row)): 
            sector = headers[j]
            # Exclude 'Total' columns to prevent double-counting in DAX
            if sector.lower().startswith("total") or "col_" in sector.lower():
                continue
            
            try:
                val_float = float(row[j]) if pd.notna(row[j]) else 0.0
            except:
                val_float = 0.0
                
            data.append({
                "State": current_state,
                "Year": year,
                "Sector": sector,
                "NSVA_Value": val_float
            })

df_long = pd.DataFrame(data)
