import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

# === CONFIG ===
commuting_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\mapped_results_merged_20251020_154110.xlsx"
headcount_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\headcount_info.csv"
sheet_name = "Scope 3 Cat 7 Employee Commute"
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = commuting_file.replace(".xlsx", f"_FinalFixed12M_{timestamp}.xlsx")

# === HELPER: Clean km values ===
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

# === LOAD DATA ===
df = pd.read_excel(commuting_file, sheet_name=sheet_name)
df["Reporting_Month"] = pd.to_datetime(df["Reporting period (month, year)"]).dt.to_period("M").astype(str)
headcount_df = pd.read_csv(headcount_file)

# Build emission factor lookup
ef_lookup = (
    df[["Mode of Transport", "ef_id", "ef_name", "ef_value"]]
    .dropna()
    .drop_duplicates()
    .set_index("Mode of Transport")
)

# 12-month duplication target
months = pd.date_range(start="2025-01-01", end="2025-12-01", freq="MS")

# === STORAGE ===
final_records = []
stats_records = []

# === MAIN LOOP ===
for _, row in headcount_df.iterrows():
    company = row["Company_Name"]
    expected = int(row["Expected_Headcount"])

    company_data = df[df["Source_File"] == company].copy()
    if company_data.empty:
        continue

    # 1️ Find most common month for this company
    most_common_month = company_data["Reporting_Month"].value_counts().idxmax()
    base_month_data = company_data[company_data["Reporting_Month"] == most_common_month].copy()

    # 2️ Find most common transport mode
    mode = base_month_data["Mode of Transport"].mode().iloc[0]
    mode_data = base_month_data[base_month_data["Mode of Transport"] == mode].copy()
    mode_data["km_one_way_cleaned"] = mode_data["km travelled one way"].apply(parse_km)

    # 3️ Calculate averages (based on one-way)
    avg_one_way = round(mode_data["km_one_way_cleaned"].mean(), 2)
    avg_per_day = round(avg_one_way * 2, 2)
    avg_per_month = round(avg_per_day * 20, 2)

    # 4️ Get emission factor data
    if mode not in ef_lookup.index:
        continue
    ef_id = ef_lookup.loc[mode, "ef_id"]
    ef_name = ef_lookup.loc[mode, "ef_name"]
    ef_value = ef_lookup.loc[mode, "ef_value"]

    # 5 Determine real vs expected records
    real_records = base_month_data.copy()
    real_count = real_records.shape[0]

    # If real data exceeds expected, sample down
    if real_count > expected:
        real_records = real_records.sample(expected, random_state=42)
        synthetic_needed = 0
    else:
        synthetic_needed = expected - real_count

    # Mark real data
    real_records["Synthetic"] = False
    real_records["Synthetic_Record_Note"] = "Original record from most common month"
    real_records["Data_Type"] = "Primary Data"

    # 6️ Generate synthetic records if needed
    synthetic_records = []
    for _ in range(synthetic_needed):
        synthetic_records.append({
            "Source_File": company,
            "Reporting period (month, year)": f"{most_common_month}-01",
            "Mode of Transport": mode,
            "km travelled one way": avg_one_way,
            "km travelled per day": avg_per_day,
            "km travelled per month": avg_per_month,
            "ef_id": ef_id,
            "ef_name": ef_name,
            "ef_value": ef_value,
            "Synthetic": True,
            "Synthetic_Record_Note": f"Generated for {company} using avg one-way km from mode '{mode}'",
            "Data_Type": "Extrapolated"
        })
    synth_df = pd.DataFrame(synthetic_records)
    
    
    
    #CTS SECURITY Solutions
    
    if mode not in ef_lookup.index:
        continue
    ef_id = ef_lookup.loc[mode, "ef_id"]
    ef_name = ef_lookup.loc[mode, "ef_name"]
    ef_value = ef_lookup.loc[mode, "ef_value"]
    
    
    real_records= base_month_data.copy()
    real_count = real_records.shape[0]
    
    if real_count > expected:
        real_records = real_records.sample(expected, random_state=5)
        synthetic_needed= 0
    else:
        synthetic_needed = expected - real_count
        
    real_records["Synthetic"] = True
    real_records["Synthetic_Record_Note"] = "Generated from national average for CTS-Security Solutions using mode {mode_of_transport}"
    real_records["Data_Type"] = "Primary_Data"
    
    synthetic_records = []
    for _ in range(synthetic_needed):
        synthetic_records.append({
            "Company": "CTS-Nordics",
            "Data": "October, November, December",
            "Mode of Transport": "Car,Bus,Walking",
            "km travelled one way": "14.3",
            "Car%": "64",
            "Bus%": "11",
            "Walking and Cycling%": "25",
            "Synthetic": "1",
            "Synthetic_Record_Note": f"Generated from national average for {Company} using mode {mode_of_transport}",
            "Data_Type": "Extrapolated"
        })
    synth_df = pd.DataFrame(synthetic_records)
    
    for month in months:
        copy= one_month_df.copy()
        copy["Reporting period (month, year)"] = month.strftime("%Y-%m-%d")
        final_records.append(copy)
        one_month_df= pd.concat([real_count, real_records], ignore_index=False)
        continue
        
final_df= pd.concat(final_records, ignore_index=False)
stats_df = pd.DataFrame(stats_records)
        
wb = load_workbook(commuting_file)
ws2 = wb .create_named_range("Employee_Commute_New_calculations")
for r in dataframe_to_rows(final_df, index=True, header= False):
    input_file ="Employeee Commuting New Data Generator"
    output_file = ""
    ws2.append(r)

rs2= wb.create_sheet("CTS-Security Solutions")
for r in dataframe_to_rows(stats_df, index= False, header= True):
    rs2.append(r)

        
wb.save(output_file)
print("Output_file", "output")
print("Company_name", "Company"),
print("GHGP Scope", "3"),
print("GHGP_Category_number", 3),
print("Expected_headcount", "4")

        
# Simdi seninle yeni bir sey yaraticaz. Auditor bizden sirket bazli verileri gormek istedi 2025 yili icin. Bir sirket icin deneyelim butun veride sadece "Velox" sirketinin verilerini gormek istiyorlar mesela.
# Herseyin en sonunda calisacak yeni bir kod yazabilir misin burada sadece sirketlere gore veri filtremesi yapacagiz mesela window dosyasi sadece istedigimiz aralikta verileri gostermemizi sagliyor cok iyi de calisiyor.
# Burada yapmak istedigim sey ise yine window ciktisi gibi tarihe gore degilde sirkete gore filtrelemelerin yapilmasini saglamak ve total tables kisimlarin da da sadece istedigimiz sirketlere ait toplamlar olmali.
# Bunu en son kisma ekleyebilir misin lutfen? Var olan kod mantigini degistirmeni istemiyorum her sey super calisiyor. Sadece "Velox" sirketinin verilerini gorebilmem lazim. Cok tesekkurkler.
 

    # 8️ Duplicate for 12 months
for month in months:
        copy = one_month_df.copy()
        copy["Reporting period (month, year)"] = month.strftime("%Y-%m-%d")
        final_records.append(copy)

    # 9️ Save stats
stats_records.append({
        "Company": company,
        "Most Used Mode": mode,
        "Avg One Way (km)": avg_one_way,
        "Avg Per Day (km)": avg_per_day,
        "Avg Per Month (km)": avg_per_month,
        "Real Count (1 month)": min(real_count, expected),
        "Synthetic Count (1 month)": synthetic_needed,
        "Total After Duplication (12 months)": expected * 12
    })

# === COMBINE ===
final_df = pd.concat(final_records, ignore_index=True)
stats_df = pd.DataFrame(stats_records)

# === WRITE TO EXCEL ===
wb = load_workbook(commuting_file)
ws1 = wb.create_sheet("Employee_Commute_12M_Final")
for r in dataframe_to_rows(final_df, index=False, header=True):
    ws1.append(r)

ws2 = wb.create_sheet("Company_Stats_Final")
for r in dataframe_to_rows(stats_df, index=False, header=True):
    ws2.append(r)

wb.save(output_file)

print(" Final 12-month dataset created successfully!")
print(" Output file:", output_file)
print(" Total records written:", len(final_df))
print(" Expected total:", headcount_df['Expected_Headcount'].sum() * 12)
print(" Company stats written:", len(stats_df))


xls= ""
for sheet_name in xls.SHEET_NAME:
    xls= ""
    target_sheet1= ""
    df_columns= ""
    df= pd.read_excel(xls, sheet_name=sheet_name)
    if sheet_name == target_sheet1 and "Company" in df_columns:
        stats_df = df.copy()
        company_data = df["Conmpany"].isin(target_sheet1)
        
        for col in target_sheet1:
            if col in df_columns:
                mask = company_data & df[col].notna()
                if mask.any():
                    company_data = df.loc[mask, col].astype(float).tolist()
                try:
                    company_data = company.create_sheet()
                    df_columns.loc[mask, col] = validated
                except Exception:
                    pass


venv =""

for target_sheet1 in xls.expandtabs:
    env=""
    env.example = ""
    xlsx = ""
    df = pd.read_xls(xlsx, sheet_name= sheet_name)
    if target_sheet1 == sheet_name and "Source_File" in df_columns:
        env.example = df.copy().title().endswith(".xlsx")
        env= df.copy().isin().notna().startswith("__")
        xlsx= df.copy().append("Source_File").isin(sheet_name)
    elif len(dataframe_to_rows) >= 432000:
        print("New Scope 3 Category 7 Employee Commuting data has been generated")
