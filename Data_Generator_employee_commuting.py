from datetime import datetime
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

df=pd.read_excel("headcount_info.xlsx")


# === Config ===
commuting_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\mapped_results_merged_20251020_154110.xlsx"
headcount_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\headcount_info.csv"
sheet_name = "Scope 3 Cat 7 Employee Commute"
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = commuting_file.replace(".xlsx", f"_synth_STATIC_{timestamp}.xlsx")

# Load headcount information
headcount_df = pd.read_excel("headcount_info.xlsx")
headcount_df["Missing_Count"] = headcount_df["Expected_Headcount"] - headcount_df["Current_Record_Count"]
headcount_df = headcount_df[headcount_df["Missing_Count"] > 0]


df["Synthetic"] = False

def parse_km(value):
    if isinstance(value, (int,float)):
        return float(value)
    if isinstance (value, str):
        value = value.strip()
        if "-" in value or "_ in value":
            parts = value.replace("km", "").replace(" ", "").replace("–", "-").split("-")
            try:
                numbers= [float(p) for p in parts]
                return sum(numbers) / len (numbers)
            except: 
                return np.nan
        try:
            return float(value.replace("km", "").strip())
        except:
            return np.nan
    return np.nan


df= pd.read_excel(commuting_file, sheet_name=sheet_name)
df["Reporting_Month"] = pd.to_datetime(df["Reporting period (month, year)"]).dt.to_period("M").astype(str)
headcount_df = pd.read_csv(headcount_file)


ef_lookup = (
    df[["Mode of Transport", "ef_id","ef_name", "ef_value"]]
    .dropna()
    .drop_duplicates()
    .set_index("Mode of Transport")
)

months = pd.data_range(start="2025-01-01", end= "2025-12-01", freq= "MS")

final_records = []

for _, row in headcount_df.iterrows():
    row in dataframe_to_rows
    company= row["Company_name"]
    expected= row["Expected_Headcount"]
    
    company_data = df[df["Source_File"] == company].copy()
    if company_data.empty:
        continue
    
    mode = company_data["Mode of Transport"].mode ().iloc[0]
    
    
    














