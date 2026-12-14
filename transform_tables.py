#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SET Factsheet Data Transformer (Complete 30-Table Separation)
===========================================================
อ่านข้อมูลดิบจากโฟลเดอร์ data_factsheet/ และ listedCompanies_th_TH.csv
แยกจัดโครงสร้างออกเป็นไฟล์ CSV แยกรายเรื่องตามทุก TableName ใน XPATH_MAPPINGS (30 ตาราง)
ลงในโฟลเดอร์ data_tables/ โดยจะลบโฟลเดอร์ data_tables/ เดิมทิ้งอัตโนมัติทุกครั้งที่รันใหม่
"""

import re
import shutil
import sys
from pathlib import Path
import pandas as pd

# ตั้งค่า UTF-8 และ flush log ทันที (รองรับทั้ง Local และ GitHub Actions)
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)
    except Exception:
        pass

# ==========================================
# CONFIGURATION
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

# กำหนดรูปแบบและชื่อไฟล์ปลายทางสำหรับทุก TableName ใน XPATH_MAPPINGS (ครบทั้ง 30 รายการ)
# ประเภท:
#   - "text_single" : ข้อความเดี่ยวต่อบริษัท (Symbol, Content)
#   - "text_multi"  : ข้อความหลายกล่องย่อยต่อบริษัท (Symbol, ItemIndex, FieldLabel, FieldValue, Content)
#   - "annual_rpt"  : ลิงก์รายงานประจำปี (Symbol, AnnualReportURL)
#   - "news"        : ข้อความข่าวและลิงก์ข่าว (Symbol, NewsText, NewsURL)
#   - "table_long"  : ตาราง HTML ที่หัวคอลัมน์เป็นงวดเวลา/วันที่ แปลงเป็น Long Format (Symbol, Item, Period, Value)
#   - "table_wide"  : ตาราง HTML ที่คอลัมน์เป็นฟิลด์คงที่ คงรูปแบบ Wide Format ตามหัวตารางจริง
TABLE_SPECS: dict[str, tuple[str, str]] = {
    # กลุ่มข้อมูล Text เดี่ยว
    "Name": ("name.csv", "text_single"),
    "Last Update": ("last_update.csv", "text_single"),
    "Company Info": ("company_info.csv", "text_single"),
    "Basic Information": ("basic_information.csv", "text_single"),
    "Nature Business": ("nature_business.csv", "text_single"),
    "Dividend Policy": ("dividend_policy.csv", "text_single"),
    "Auditor": ("auditor.csv", "text_single"),

    # กลุ่มข้อมูล Text หลายรายการย่อยต่อบริษัท
    "Basic Content 1": ("basic_content_1.csv", "text_multi"),
    "Basic Content 2": ("basic_content_2.csv", "text_multi"),
    "Card Minimal Left": ("card_minimal_left.csv", "text_multi"),
    "Card Minimal Right": ("card_minimal_right.csv", "text_multi"),

    # กลุ่มลิงก์และข่าว
    "Annual Report": ("annual_report.csv", "annual_rpt"),
    "News Wrapper": ("news_wrapper.csv", "news"),

    # กลุ่มตาราง HTML แบบ Wide Format (คอลัมน์คงที่ตามหัวตาราง)
    "Card Holder": ("card_holder.csv", "table_wide"),
    "Card Board": ("card_board.csv", "table_wide"),
    "Adjust Price": ("adjust_price.csv", "table_wide"),
    "Return": ("return.csv", "table_wide"),
    "Dividend": ("dividend.csv", "table_wide"),
    "FinanStateSubmit": ("finan_state_submit.csv", "table_wide"),
    "Cap": ("cap.csv", "table_wide"),
    "Sign": ("sign.csv", "table_wide"),
    "Oth": ("oth.csv", "table_wide"),
    "Alert": ("alert.csv", "table_wide"),

    # กลุ่มตาราง HTML แบบ Long Format (หัวคอลัมน์เป็นงวดบัญชี/วันที่)
    "Stat": ("stat.csv", "table_long"),
    "BS": ("bs.csv", "table_long"),
    "PL": ("pl.csv", "table_long"),
    "CF": ("cf.csv", "table_long"),
    "Ratio": ("ratio.csv", "table_long"),
    "Change": ("change.csv", "table_long"),
    "Cycle": ("cycle.csv", "table_long"),
}


# ==========================================
# HELPER FUNCTIONS
# ==========================================


def setup_output_directory() -> None:
    """ลบโฟลเดอร์ปลายทางเดิมทิ้งทั้งหมดอัตโนมัติและสร้างใหม่"""
    if OUTPUT_DIR.exists():
        shutil.rmtree(OUTPUT_DIR)
        print(f"🗑️ ลบโฟลเดอร์เดิม {OUTPUT_DIR} เรียบร้อยแล้ว")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"✅ สร้างโฟลเดอร์ใหม่ {OUTPUT_DIR} แล้ว")


def extract_symbol(url: str) -> str:
    """ดึงชื่อย่อหุ้นจาก URL เช่น .../quote/PTT/factsheet -> PTT"""
    parts = str(url).strip().rstrip("/").split("/")
    return parts[-2] if len(parts) >= 2 else ""


def to_snake_case(name: str) -> str:
    """แปลงชื่อ TableName เป็นชื่อไฟล์ snake_case กรณีมี TableName ใหม่เพิ่มในอนาคต"""
    s = re.sub(r"([a-z0-9])([A-Z])", r"\1_\2", name.strip())
    s = re.sub(r"[^a-zA-Z0-9]+", "_", s).strip("_").lower()
    return s or "unknown_table"


def clean_cell(val) -> str:
    """ทำความสะอาดค่าในเซลล์ให้เป็น string ที่พร้อมใช้งาน"""
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() == "nan" else s


def load_all_raw_data() -> pd.DataFrame:
    """รวมไฟล์ CSV ทุก Sector (หรือ single_company.csv กรณี Test Mode) และเติมคอลัมน์ Symbol"""
    dfs = []
    for filename in SECTOR_FILES:
        file_path = INPUT_DIR / filename
        if file_path.exists():
            df = pd.read_csv(file_path, dtype=str, encoding="utf-8-sig", low_memory=False)
            df.columns = df.columns.astype(str).str.strip()
            df["SourceSectorFile"] = filename.replace("_company.csv", "").upper()
            dfs.append(df)

    # รองรับกรณีรันทดสอบด้วย --test-stocks ซึ่งสร้าง single_company.csv
    if not dfs and (INPUT_DIR / "single_company.csv").exists():
        df = pd.read_csv(
            INPUT_DIR / "single_company.csv", dtype=str, encoding="utf-8-sig", low_memory=False
        )
        df.columns = df.columns.astype(str).str.strip()
        df["SourceSectorFile"] = "SINGLE"
        dfs.append(df)

    if not dfs:
        raise FileNotFoundError(f"ไม่พบไฟล์ข้อมูลตั้งต้นใน {INPUT_DIR}")

    raw_df = pd.concat(dfs, ignore_index=True)
    raw_df["TableName"] = raw_df["TableName"].astype(str).str.strip()
    raw_df["URL"] = raw_df["URL"].astype(str).str.strip()
    raw_df["Symbol"] = raw_df["URL"].apply(extract_symbol)
    return raw_df


def export_master_listed_companies() -> None:
    """คัดลอกและจัดรูปแบบไฟล์รายชื่อหลักทรัพย์ตั้งต้นแยกไว้ต่างหาก"""
    if not MASTER_CSV.exists():
        return
    master = pd.read_csv(MASTER_CSV, dtype=str, encoding="utf-8-sig", low_memory=False)
    master.columns = master.columns.astype(str).str.strip()
    if "หลักทรัพย์" in master.columns:
        master = master.rename(columns={"หลักทรัพย์": "Symbol"})
        master["Symbol"] = master["Symbol"].astype(str).str.strip()
    out_path = OUTPUT_DIR / "listed_companies.csv"
    master.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"💾 listed_companies.csv: {len(master):,} แถว")


# ==========================================
# PARSERS BY DATA TYPE
# ==========================================


def parse_text_single(sub: pd.DataFrame) -> pd.DataFrame:
    """แปลงข้อมูลประเภทข้อความเดี่ยวต่อบริษัท (Symbol, Content)"""
    records = []
    if not sub.empty and "Column1" in sub.columns:
        for symbol, group in sub.groupby("Symbol", sort=False):
            texts = [
                clean_cell(v)
                for v in group["Column1"]
                if clean_cell(v) and clean_cell(v) != "ไม่มีข้อมูล"
            ]
            # ตัดข้อความซ้ำแต่รักษาลำดับ
            unique_texts = list(dict.fromkeys(texts))
            if unique_texts:
                records.append({"Symbol": symbol, "Content": "\n".join(unique_texts)})
    return pd.DataFrame(records, columns=["Symbol", "Content"])


def parse_text_multi(sub: pd.DataFrame) -> pd.DataFrame:
    """แปลงข้อมูลประเภทกล่องข้อความย่อยหลายรายการต่อบริษัท"""
    records = []
    if not sub.empty and "Column1" in sub.columns:
        for symbol, group in sub.groupby("Symbol", sort=False):
            idx = 0
            for _, row in group.iterrows():
                text = clean_cell(row.get("Column1"))
                if not text or text == "ไม่มีข้อมูล":
                    continue
                idx += 1
                lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
                field_label = lines[0] if len(lines) >= 2 else ""
                field_value = " ".join(lines[1:]) if len(lines) >= 2 else text
                records.append(
                    {
                        "Symbol": symbol,
                        "ItemIndex": idx,
                        "FieldLabel": field_label,
                        "FieldValue": field_value,
                        "Content": text,
                    }
                )
    return pd.DataFrame(
        records, columns=["Symbol", "ItemIndex", "FieldLabel", "FieldValue", "Content"]
    )


def parse_annual_report(sub: pd.DataFrame) -> pd.DataFrame:
    """แปลงลิงก์รายงานประจำปี (รองรับหลายปีต่อบริษัท)"""
    records = []
    if not sub.empty and "Column1" in sub.columns:
        for _, row in sub.iterrows():
            link = clean_cell(row.get("Column1"))
            if link and link != "ไม่มีข้อมูล":
                records.append({"Symbol": row["Symbol"], "AnnualReportURL": link})
    return pd.DataFrame(records, columns=["Symbol", "AnnualReportURL"]).drop_duplicates()


def parse_news(sub: pd.DataFrame) -> pd.DataFrame:
    """แปลงข้อความข่าวและแยก URL ข่าวออกเป็นรายแถว"""
    records = []
    if not sub.empty and "Column1" in sub.columns:
        for _, row in sub.iterrows():
            symbol = row["Symbol"]
            text = clean_cell(row.get("Column1"))
            raw_links = clean_cell(row.get("Column2"))
            links = [u.strip() for u in raw_links.split("\n") if u.strip()]
            if links:
                for link in links:
                    records.append({"Symbol": symbol, "NewsText": text, "NewsURL": link})
            elif text and text != "ไม่มีข้อมูล":
                records.append({"Symbol": symbol, "NewsText": text, "NewsURL": None})
    return pd.DataFrame(
        records, columns=["Symbol", "NewsText", "NewsURL"]
    ).drop_duplicates()


def parse_html_table(sub: pd.DataFrame, unpivot: bool) -> pd.DataFrame:
    """แปลงข้อมูลจาก HTML <table> รายตัวอักษรย่อหุ้น (รองรับทั้ง Long และ Wide Format)"""
    col_names = [c for c in sub.columns if c.startswith("Column")]
    records = []

    if not sub.empty and col_names:
        for symbol, group in sub.groupby("Symbol", sort=False):
            if group.empty:
                continue

            # กรณีไม่มี <table> ในหน้าเว็บ (เช่น มีข้อความ "ไม่มีข้อมูล" หรือข้อความแจ้งเตือนเพียง 1 แถว)
            if len(group) == 1:
                first_val = clean_cell(group.iloc[0].get("Column1"))
                second_val = clean_cell(group.iloc[0].get("Column2"))
                if not second_val:
                    if first_val and first_val != "ไม่มีข้อมูล" and not unpivot:
                        records.append({"Symbol": symbol, "Note_Text": first_val})
                    continue

            # แถวแรกของแต่ละบริษัทคือ Header จริงของตารางนั้น
            header_row = group.iloc[0]
            headers = []
            valid_cols = []
            for idx, c in enumerate(col_names):
                h_val = clean_cell(header_row.get(c))
                if h_val:
                    if h_val.startswith("Unnamed:") or h_val == str(idx):
                        h_val = "Item" if idx == 0 else f"Col_{idx}"
                    headers.append(h_val)
                    valid_cols.append(c)

            if not valid_cols:
                continue

            data_rows = group.iloc[1:]
            for _, row in data_rows.iterrows():
                values = [clean_cell(row.get(c)) for c in valid_cols]
                # ข้ามแถวที่ไม่มีข้อมูลหรือแถว Header ซ้ำ
                if values == headers or all(v in ("", "ไม่มีข้อมูล") for v in values):
                    continue

                if unpivot and len(headers) >= 2:
                    item_name = values[0]
                    for col_header, cell_val in zip(headers[1:], values[1:]):
                        records.append(
                            {
                                "Symbol": symbol,
                                "Item": item_name,
                                "Period": col_header,
                                "Value": cell_val if cell_val != "" else None,
                            }
                        )
                else:
                    row_dict = {"Symbol": symbol}
                    for col_header, cell_val in zip(headers, values):
                        # ป้องกันชื่อคอลัมน์ซ้ำกันในตารางเดียวกัน
                        col_key = col_header
                        suffix = 2
                        while col_key in row_dict:
                            col_key = f"{col_header}_{suffix}"
                            suffix += 1
                        row_dict[col_key] = cell_val if cell_val != "" else None
                    records.append(row_dict)

    if not records:
        if unpivot:
            return pd.DataFrame(columns=["Symbol", "Item", "Period", "Value"])
        return pd.DataFrame(columns=["Symbol"])

    return pd.DataFrame(records)


# ==========================================
# MAIN EXECUTION
# ==========================================


def process_single_table(raw_df: pd.DataFrame, table_name: str, filename: str, mode: str) -> None:
    """ประมวลผลและบันทึก 1 TableName ลง 1 ไฟล์ CSV"""
    sub = raw_df[raw_df["TableName"] == table_name].copy()

    if mode == "text_single":
        df_out = parse_text_single(sub)
    elif mode == "text_multi":
        df_out = parse_text_multi(sub)
    elif mode == "annual_rpt":
        df_out = parse_annual_report(sub)
    elif mode == "news":
        df_out = parse_news(sub)
    elif mode == "table_long":
        df_out = parse_html_table(sub, unpivot=True)
    elif mode == "table_wide":
        df_out = parse_html_table(sub, unpivot=False)
    else:
        raise ValueError(f"ไม่รู้จักโหมดการแปลงข้อมูล: {mode}")

    out_path = OUTPUT_DIR / filename
    df_out.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"💾 [{table_name:<18}] -> {filename:<26} ({len(df_out):,} แถว)")


def main() -> None:
    print("🔄 เริ่มประมวลผลจัดโครงสร้างตารางแยกครบทุก TableName...")
    setup_output_directory()
    raw_df = load_all_raw_data()

    # 1. บันทึกไฟล์รายชื่อหลักทรัพย์ตั้งต้นแยกไว้ต่างหาก
    export_master_listed_companies()

    # 2. ประมวลผลทั้ง 30 TableName ตามลำดับใน TABLE_SPECS
    for table_name, (filename, mode) in TABLE_SPECS.items():
        process_single_table(raw_df, table_name, filename, mode)

    # 3. Fallback: หากในอนาคตเพิ่ม XPath ใหม่ใน set.py จะถูกแยกไฟล์ให้อัตโนมัติด้วย
    extra_tables = [
        t for t in raw_df["TableName"].dropna().unique() if t and t not in TABLE_SPECS
    ]
    for table_name in extra_tables:
        filename = f"{to_snake_case(table_name)}.csv"
        process_single_table(raw_df, table_name, filename, "table_wide")

    total_files = len(list(OUTPUT_DIR.glob("*.csv")))
    print(f"\n✨ เสร็จสมบูรณ์! สร้างไฟล์แยกเรื่องทั้งหมด {total_files} ไฟล์ใน {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
