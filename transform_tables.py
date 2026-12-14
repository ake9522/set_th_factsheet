#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SET Factsheet Data Transformer
==============================
อ่านไฟล์ข้อมูลดิบจากโฟลเดอร์ data_factsheet/ และ listedCompanies_th_TH.csv
เพื่อจัดโครงสร้างใหม่เป็นตารางมาตรฐาน (Dimension & Fact Tables) ลงในโฟลเดอร์ data_tables/
โดยจะลบโฟลเดอร์ data_tables/ เดิมทิ้งอัตโนมัติทุกครั้งที่รันใหม่
"""

import shutil
import sys
from pathlib import Path
import pandas as pd

# ให้แสดงผล UTF-8 และ flush log ทันที (รองรับทั้ง Local และ GitHub Actions)
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)
    except Exception:
        pass

# ==========================================
# CONFIGURATION (อ้างอิงตำแหน่งไฟล์สคริปต์เหมือน set.py)
# ==========================================
BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "data_factsheet"
OUTPUT_DIR = BASE_DIR / "data_tables"
MASTER_CSV = BASE_DIR / "listedCompanies_th_TH.csv"

SECTOR_FILES = [
    "agro_company.csv",
    "consump_company.csv",
    "fincial_company.csv",
    "indus_company.csv",
    "propcon_company.csv",
    "resourc_company.csv",
    "service_company.csv",
    "tech_company.csv",
    "na_company.csv",
]


def setup_output_directory() -> None:
    """ลบโฟลเดอร์ปลายทางเดิมทิ้งทั้งหมดและสร้างใหม่"""
    if OUTPUT_DIR.exists():
        shutil.rmtree(OUTPUT_DIR)
        print(f"🗑️ ลบโฟลเดอร์เดิม {OUTPUT_DIR} เรียบร้อยแล้ว")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"✅ สร้างโฟลเดอร์ใหม่ {OUTPUT_DIR} แล้ว")


def extract_symbol(url: str) -> str:
    """ดึงชื่อย่อหุ้นจาก URL เช่น .../quote/PTT/factsheet -> PTT"""
    parts = str(url).strip().rstrip("/").split("/")
    return parts[-2] if len(parts) >= 2 else ""


def load_all_raw_data() -> pd.DataFrame:
    """รวมไฟล์ CSV ทุก Sector เข้าด้วยกันและเติมคอลัมน์ Symbol"""
    dfs = []
    for filename in SECTOR_FILES:
        file_path = INPUT_DIR / filename
        if not file_path.exists():
            continue
        df = pd.read_csv(file_path, dtype=str, encoding="utf-8-sig", low_memory=False)
        df.columns = df.columns.astype(str).str.strip()
        df["SourceSectorFile"] = filename.replace("_company.csv", "").upper()
        dfs.append(df)

    if not dfs:
        raise FileNotFoundError(f"ไม่พบไฟล์ข้อมูลตั้งต้นใน {INPUT_DIR}")

    raw_df = pd.concat(dfs, ignore_index=True)
    raw_df["TableName"] = raw_df["TableName"].astype(str).str.strip()
    raw_df["URL"] = raw_df["URL"].astype(str).str.strip()
    raw_df["Symbol"] = raw_df["URL"].apply(extract_symbol)
    return raw_df


def build_dim_company(raw_df: pd.DataFrame) -> pd.DataFrame:
    """1. สร้างตาราง Master ข้อมูลบริษัท (รวม Master List + ข้อมูล Text จาก Factsheet)"""
    text_tables = [
        "Name",
        "Last Update",
        "Company Info",
        "Basic Information",
        "Nature Business",
        "Dividend Policy",
        "Auditor",
        "Annual Report",
    ]
    sub = raw_df[raw_df["TableName"].isin(text_tables)].copy()

    if sub.empty or "Column1" not in sub.columns:
        pivoted = pd.DataFrame(columns=["Symbol"])
    else:
        pivoted = (
            sub.dropna(subset=["Column1"])
            .groupby(["Symbol", "TableName"], as_index=False)["Column1"]
            .agg(
                lambda s: " | ".join(
                    dict.fromkeys(
                        v.strip()
                        for v in s
                        if str(v).strip() and str(v).lower() != "nan"
                    )
                )
            )
            .pivot(index="Symbol", columns="TableName", values="Column1")
            .reset_index()
        )
        pivoted.columns.name = None

    # เชื่อมกับ Master List ตั้งต้น
    if MASTER_CSV.exists():
        master = pd.read_csv(MASTER_CSV, dtype=str, encoding="utf-8-sig", low_memory=False)
        master.columns = master.columns.astype(str).str.strip()
        if "หลักทรัพย์" in master.columns:
            master = master.rename(columns={"หลักทรัพย์": "Symbol"})
            master["Symbol"] = master["Symbol"].astype(str).str.strip()
            pivoted = pd.merge(master, pivoted, on="Symbol", how="outer")

    return pivoted


def parse_html_table_group(
    raw_df: pd.DataFrame, table_names: list[str], unpivot: bool = True
) -> pd.DataFrame:
    """2. แปลงกลุ่ม TableName ที่มาจาก HTML <table> โดยจับคู่ Header รายบริษัทก่อนรวมตาราง"""
    sub = raw_df[raw_df["TableName"].isin(table_names)].copy()
    col_names = [c for c in sub.columns if c.startswith("Column")]
    records = []

    for (symbol, table_name), group in sub.groupby(["Symbol", "TableName"], sort=False):
        if group.empty:
            continue

        first_val = str(group.iloc[0].get("Column1", "")).strip()
        third_val = str(group.iloc[0].get("Column3", "")).strip()
        if first_val in ("ไม่มีข้อมูล", "nan", "") and third_val in ("ไม่มีข้อมูล", "nan", ""):
            continue

        # แถวแรกของแต่ละบริษัทคือ Header จริงของตารางนั้น
        header_row = group.iloc[0]
        headers = []
        valid_cols = []
        for c in col_names:
            h_val = str(header_row.get(c, "")).strip()
            if h_val and h_val.lower() != "nan":
                headers.append(h_val)
                valid_cols.append(c)

        if not valid_cols:
            continue

        data_rows = group.iloc[1:]
        for _, row in data_rows.iterrows():
            values = [str(row.get(c, "")).strip() for c in valid_cols]
            if values == headers or all(v in ("", "nan", "ไม่มีข้อมูล") for v in values):
                continue

            if unpivot and len(headers) >= 2:
                item_name = values[0]
                for col_header, cell_val in zip(headers[1:], values[1:]):
                    records.append(
                        {
                            "Symbol": symbol,
                            "TableName": table_name,
                            "Item": item_name,
                            "Period_Or_Metric": col_header,
                            "Value": None if cell_val.lower() == "nan" else cell_val,
                        }
                    )
            else:
                row_dict = {"Symbol": symbol, "TableName": table_name}
                for col_header, cell_val in zip(headers, values):
                    row_dict[col_header] = None if cell_val.lower() == "nan" else cell_val
                records.append(row_dict)

    if not records and unpivot:
        return pd.DataFrame(
            columns=["Symbol", "TableName", "Item", "Period_Or_Metric", "Value"]
        )
    return pd.DataFrame(records)


def build_fact_news(raw_df: pd.DataFrame) -> pd.DataFrame:
    """3. แยกข่าวและลิงก์ข่าวออกมาเป็นตารางเฉพาะ"""
    sub = raw_df[raw_df["TableName"] == "News Wrapper"].copy()
    records = []
    for _, row in sub.iterrows():
        symbol = row["Symbol"]
        text = str(row.get("Column1", "")).strip()
        links = [
            u.strip()
            for u in str(row.get("Column2", "")).split("\n")
            if u.strip() and u.strip().lower() != "nan"
        ]
        if links:
            for link in links:
                records.append({"Symbol": symbol, "NewsText": text, "NewsURL": link})
        elif text and text.lower() != "nan":
            records.append({"Symbol": symbol, "NewsText": text, "NewsURL": None})

    return pd.DataFrame(
        records, columns=["Symbol", "NewsText", "NewsURL"]
    ).drop_duplicates()


def main() -> None:
    print("🔄 เริ่มประมวลผลจัดโครงสร้างตาราง (Transform)...")
    setup_output_directory()
    raw_df = load_all_raw_data()

    # 1. ตารางข้อมูลบริษัท (Master Dimension)
    dim_company = build_dim_company(raw_df)
    dim_company.to_csv(OUTPUT_DIR / "dim_company.csv", index=False, encoding="utf-8-sig")
    print(f"💾 dim_company.csv: {len(dim_company):,} แถว")

    # 2. ตารางงบการเงินและอัตราส่วนสำคัญ (Long Format เพื่อป้องกันงวดบัญชีไม่ตรงกัน)
    fin_tables = ["BS", "PL", "CF", "Ratio", "Change", "Cycle"]
    fact_financials = parse_html_table_group(raw_df, fin_tables, unpivot=True)
    fact_financials.to_csv(
        OUTPUT_DIR / "fact_financials.csv", index=False, encoding="utf-8-sig"
    )
    print(f"💾 fact_financials.csv: {len(fact_financials):,} แถว")

    # 3. ตารางผู้ถือหุ้นรายใหญ่ กรรมการ เงินปันผล และสถิติตลาด (Wide Format)
    table_outputs = [
        (["Card Holder"], "dim_shareholders.csv"),
        (["Card Board"], "dim_board.csv"),
        (["Dividend"], "fact_dividends.csv"),
        (["Stat", "Return", "Adjust Price"], "fact_market_stats.csv"),
    ]
    for tbl_names, out_name in table_outputs:
        df_tbl = parse_html_table_group(raw_df, tbl_names, unpivot=False)
        df_tbl.to_csv(OUTPUT_DIR / out_name, index=False, encoding="utf-8-sig")
        print(f"💾 {out_name}: {len(df_tbl):,} แถว")

    # 4. ตารางข่าว
    fact_news = build_fact_news(raw_df)
    fact_news.to_csv(OUTPUT_DIR / "fact_news.csv", index=False, encoding="utf-8-sig")
    print(f"💾 fact_news.csv: {len(fact_news):,} แถว")

    print("✨ จัดโครงสร้างตารางเสร็จสมบูรณ์")


if __name__ == "__main__":
    main()
