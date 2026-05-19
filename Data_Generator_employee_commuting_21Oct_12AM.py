import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

# File paths
commuting_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\mapped_results_merged_20251020_154110.xlsx"
headcount_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\headcount_info.csv"
sheet_name = "Scope 3 Cat 7 Employee Commute"

# Function to parse km values like "1–5 km" into average floats
def parse_km(value):
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        value = value.strip()
        if "–" in value or "-" in value:
            parts = value.replace("km", "").replace(" ", "").replace("–", "-").split("-")
            try:
                numbers = [float(p) for p in parts]
                return sum(numbers) / len(numbers)
            except:
                return np.nan
        try:
            return float(value.replace("km", "").strip())
        except:
            return np.nan
    return np.nan

# Load original commuting data
df = pd.read_excel(commuting_file, sheet_name=sheet_name)
df["Reporting_Month"] = pd.to_datetime(df["Reporting period (month, year)"]).dt.to_period("M").astype(str)

# Load headcount info
headcount_df = pd.read_csv(headcount_file)
headcount_df["Missing_Count"] = headcount_df["Expected_Headcount"] - headcount_df["Current_Record_Count"]
headcount_df = headcount_df[headcount_df["Missing_Count"] > 0]

# Create transport -> emission factor lookup table
ef_lookup = (
    df[["Mode of Transport", "ef_id", "ef_name", "ef_value"]]
    .dropna()
    .drop_duplicates()
    .set_index("Mode of Transport")
)

# Prepare list for synthetic records
synthetic_records = []

for _, row in headcount_df.iterrows():
    company = row["Company_Name"]
    target_month = row["Reporting_Month"]
    missing_count = int(row["Missing_Count"])

    # Filter data for this company and target month
    mask = (df["Source_File"] == company) & (df["Reporting_Month"] == target_month)
    company_month_data = df[mask].copy()

    if company_month_data.empty:
        continue

    # Clean km values
    company_month_data["km_one_way_cleaned"] = company_month_data["km travelled one way"].apply(parse_km)
    company_month_data["km_per_day_cleaned"] = company_month_data["km travelled per day"].apply(parse_km)
    company_month_data["km_per_month_cleaned"] = company_month_data["km travelled per month"].apply(parse_km)
    

    company_annual_data = df[mask].copy

while row in df.columns:
    company_annual_data["km_one_way_cleaned"] = company_annual_data["km travelled one way"].apply(parse_km)
    company_annual_data["km_per_day_cleaned"] = company_annual_data["km travelled per day"].apply(parse_km)
    company_annual_data["km_per_month cleaned"] = company_annual_data["km travelled per month"].apply(parse_km)
    company_annual_data["km_per_annual_cleaned"] = company_annual_data["km travelled per year"].apply(parse_km)
    
    
    for row in headcount_df.iterrows():
        company= row["Company_name"]
        target_year= row["Reporting_month"]
        missing_months= int(row["Missing_count"])
        
    mask = (df["Source_File"] == company_annual_data) & (df["Reporting_period"]) == target_year
    company_annual_data = df[mask].copy()   
        
    
    ef_lookup = (
        df[["Mode of Transport", "ef_id", "ef_name", "ef_value"]]
        .dropna()
        .fillna()
        .drop_duplicates()
        .set_index("Mode of Transport")
    )

    if row in commuting_file:
        df.columns["Month Data"] = df.columns["Mode of Transport"]
        df.columns.dropna("km_per_annual_cleaned") = company_annual_data["km travelled per year"].apply(parse_km)
        df.columns.fillna("km_per_annual_cleaned") = company_month_data["km travelled per month"].apply(parse_km)
        df.columns.drop_duplicates("km_per_cleaned") = company_annual_data["km travelled per year"].apply(parse_km)
        df.columns.get_indexer("km_per_annual_cleaned") = company_annual_data["km travelled per month"].apply(parse_km)    


    # Use most common Mode of Transport
    mode = company_month_data["Mode of Transport"].mode().iloc[0]
    avg_one_way = company_month_data["km_one_way_cleaned"].mean()
    avg_per_day = company_month_data["km_per_day_cleaned"].mean()
    avg_per_month = company_month_data["km_per_month_cleaned"].mean()

    # Emission factor
    if mode not in ef_lookup.index:
        continue

    ef_id = ef_lookup.loc[mode, "ef_id"]
    ef_name = ef_lookup.loc[mode, "ef_name"]
    ef_value = ef_lookup.loc[mode, "ef_value"]

    # Generate synthetic records
    for _ in range(missing_count):
        synthetic_records.append({
            "Source_File": company,
            "Reporting period (month, year)": f"{target_month}-01",
            "Mode of Transport": mode,
            "km travelled one way": round(np.random.normal(avg_one_way, 1), 2),
            "km travelled per day": round(np.random.normal(avg_per_day, 2), 2),
            "km travelled per month": round(np.random.normal(avg_per_month, 10), 2),
            "ef_id": ef_id,
            "ef_name": ef_name,
            "ef_value": ef_value,
            "Synthetic": True,
            "Synthetic_Record_Note": f"Generated for {company} in {target_month} using most frequent mode '{mode}'",
            "Data_Type": "Extrapolated"
        })

# Convert to DataFrame
synthetic_df = pd.DataFrame(synthetic_records)

# Add marker columns to original data
df["Synthetic"] = False
df["Synthetic_Record_Note"] = "Original record"
df["Data_Type"] = "Primary Data"



# Combine data
combined_df = pd.concat([df, synthetic_df], ignore_index=True)

# Load original Excel file
wb = load_workbook(commuting_file)
if sheet_name in wb.sheetnames:
    del wb[sheet_name]
ws = wb.create_sheet(sheet_name)

# Write data with yellow fill for synthetic rows
for r_idx, row in enumerate(dataframe_to_rows(combined_df, index=False, header=True), start=1):
    ws.append(row)
    if r_idx > 1 and combined_df.loc[r_idx - 2, "Synthetic"]:
        for cell in ws[r_idx]:
            cell.fill = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")

# Save
wb.save(commuting_file)
print(" Successfully saved with cleaned km values and highlighted synthetic data.")
