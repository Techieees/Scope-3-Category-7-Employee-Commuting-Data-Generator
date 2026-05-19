import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

# === DOSYA YOLLARI ===
commuting_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\mapped_results_merged_20251020_154110.xlsx"
headcount_file = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Employee Commuting New Data Generator\headcount_info.csv"
sheet_name = "Scope 3 Cat 7 Employee Commute"
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = commuting_file.replace(".xlsx", f"_Proportional12M_{timestamp}.xlsx")

# === KM PARSER FONKSİYONU ===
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

# === VERİLERİ YÜKLE ===
df = pd.read_excel(commuting_file, sheet_name=sheet_name)
df["Reporting_Month"] = pd.to_datetime(df["Reporting period (month, year)"]).dt.to_period("M").astype(str)
headcount_df = pd.read_csv(headcount_file)

# Emission Factor lookup tablosu
ef_lookup = df[["Mode of Transport", "ef_id", "ef_name", "ef_value"]].dropna().drop_duplicates().set_index("Mode of Transport")

# 12 aylık tekrar için ay listesi
months = pd.date_range(start="2025-01-01", end="2025-12-01", freq="MS")

# === ANA DÖNGÜ ===
final_records = []
stats_records = []

for _, row in headcount_df.iterrows():
    company = row["Company_Name"]
    expected = int(row["Expected_Headcount"])

    company_data = df[df["Source_File"] == company].copy()
    if company_data.empty:
        continue

    # 1️⃣ En çok veriye sahip ay
    most_common_month = company_data["Reporting_Month"].value_counts().idxmax()
    base_month_data = company_data[company_data["Reporting_Month"] == most_common_month].copy()

    # 2️⃣ Mode oranlarını hesapla
    mode_counts = base_month_data["Mode of Transport"].value_counts()
    mode_ratios = (mode_counts / mode_counts.sum()).to_dict()

    # 3️⃣ Gerçek veri işlemleri
    real_records = base_month_data.copy()
    real_count = real_records.shape[0]

    if real_count > expected:
        real_records = real_records.sample(expected, random_state=42)
        synthetic_needed = 0
    else:
        synthetic_needed = expected - real_count

    real_records["Synthetic"] = False
    real_records["Synthetic_Record_Note"] = "Original record from most common month"
    real_records["Data_Type"] = "Primary Data"

    # 4️⃣ Sentetik verileri orana göre oluştur
    synthetic_records = []
    for mode, ratio in mode_ratios.items():
        mode_data = base_month_data[base_month_data["Mode of Transport"] == mode].copy()
        mode_data["km_one_way_cleaned"] = mode_data["km travelled one way"].apply(parse_km)

        avg_one_way = round(mode_data["km_one_way_cleaned"].mean(), 2)
        avg_per_day = round(avg_one_way * 2, 2)
        avg_per_month = round(avg_per_day * 20, 2)

        if mode not in ef_lookup.index or pd.isna(avg_one_way):
            continue

        ef_id = ef_lookup.loc[mode, "ef_id"]
        ef_name = ef_lookup.loc[mode, "ef_name"]
        ef_value = ef_lookup.loc[mode, "ef_value"]

        count_for_mode = int(round(synthetic_needed * ratio))
        for _ in range(count_for_mode):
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
                "Synthetic_Record_Note": f"Generated for {company} using proportional mode '{mode}'",
                "Data_Type": "Extrapolated"
            })

    # 5️⃣ Tek ayı oluştur, 12 ayla çarp
    one_month_df = pd.concat([real_records, pd.DataFrame(synthetic_records)], ignore_index=True)

    for month in months:
        copy = one_month_df.copy()
        copy["Reporting period (month, year)"] = month.strftime("%Y-%m-%d")
        final_records.append(copy)

    # 6️⃣ İstatistik tut
    stats_records.append({
        "Company": company,
        "Real Count (1 month)": min(real_count, expected),
        "Synthetic Count (1 month)": len(synthetic_records),
        "Total After Duplication (12 months)": expected * 12,
        "Used Modes": ", ".join(mode_ratios.keys())
    })

# === Tüm verileri birleştir ===
final_df = pd.concat(final_records, ignore_index=True)
stats_df = pd.DataFrame(stats_records)

# === Excel'e yaz ===
wb = load_workbook(commuting_file)
ws1 = wb.create_sheet("Employee_Commute_12M_Proportional")
for r in dataframe_to_rows(final_df, index=False, header=True):
    ws1.append(r)

ws2 = wb.create_sheet("Company_Stats_Proportional")
for r in dataframe_to_rows(stats_df, index=False, header=True):
    ws2.append(r)

wb.save(output_file)

print(" Dosya başarıyla oluşturuldu!")
print(" Dosya konumu:", output_file)
print(" Toplam kayıt:", len(final_df))
print(" Şirket sayısı:", len(stats_df))
