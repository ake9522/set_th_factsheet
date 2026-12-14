#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SET Minor Shareholder & Foreign Holding History Tracker
=======================================================
อ่านข้อมูลจาก data_tables/basic_content_1.csv
แปลงข้อความให้อยู่ในรูปตารางมาตรฐาน (Clean Columns & ISO Dates)
และเขียนต่อท้ายสะสมลงใน data_history/shareholder_foreign_history.csv โดยไม่ลบข้อมูลเดิม
"""

import argparse
import re
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)
    except Exception:
        pass

# ==========================================
# CONFIGURATION
# ==========================================
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT_CSV = BASE_DIR / "data_tables" / "basic_content_1.csv"
FALLBACK_INPUT_CSV = BASE_DIR / "basic_content_1.csv"
DEFAULT_OUTPUT_DIR = BASE_DIR / "data_history"
DEFAULT_OUTPUT_CSV = DEFAULT_OUTPUT_DIR / "shareholder_foreign_history.csv"

THAI_MONTHS = {
    "ม.ค.": 1, "ก.พ.": 2, "มี.ค.": 3, "เม.ย.": 4,
    "พ.ค.": 5, "มิ.ย.": 6, "ก.ค.": 7, "ส.ค.": 8,
    "ก.ย.": 9, "ต.ค.": 10, "พ.ย.": 11, "ธ.ค.": 12,
}

FIELD_PATTERNS = {
    "minor_shareholders": re.compile(
        r"ผู้ถือหุ้นรายย่อย\s+([^\s(]+)(?:\s*\(ณ วันที่\s*([^)]+)\))?"
    ),
    "minor_shareholders_pct": re.compile(
        r"%\s*การถือหุ้นของผู้ถือหุ้นรายย่อย\s+([^\s(]+)(?:\s*\(ณ วันที่\s*([^)]+)\))?"
    ),
    "foreign_holding_pct": re.compile(
        r"การถือครองหุ้นต่างด้าว\s+([^\s(]+)(?:\s*\(ณ วันที่\s*([^)]+)\))?"
    ),
    "foreign_limit_pct": re.compile(
        r"ข้อจำกัดหุ้นต่างด้าว\s+([^\s(]+)(?:\s*\(ณ วันที่\s*([^)]+)\))?"
    ),
}

OUTPUT_COLUMNS = [
    "scrape_date",
    "Symbol",
    "minor_shareholders",
    "minor_shareholders_date",
    "minor_shareholders_pct",
    "minor_shareholders_pct_date",
    "foreign_holding_pct",
    "foreign_holding_pct_date",
    "foreign_limit_pct",
    "foreign_limit_pct_date",
]


# ==========================================
# PARSING & CLEANING FUNCTIONS
# ==========================================


def parse_thai_date(date_str: str | None) -> str | None:
    """แปลงวันที่ไทย พ.ศ. เช่น '05 มี.ค. 2569' -> '2026-03-05'"""
    if not date_str:
        return None
    s = date_str.strip()
    if s in ("-", "", "nan", "None"):
        return None

    m = re.match(r"^(\d{1,2})\s+([^\s]+)\s+(\d{4})$", s)
    if not m:
        return None

    day = int(m.group(1))
    month = THAI_MONTHS.get(m.group(2))
    if not month:
        return None

    year_be = int(m.group(3))
    year_ad = year_be - 543 if year_be > 2400 else year_be
    return f"{year_ad:04d}-{month:02d}-{day:02d}"


def parse_number(val_str: str | None, is_int: bool = False):
    """ทำความสะอาดตัวเลข ตัด comma และ % แปลง '-' เป็นค่าว่าง"""
    if not val_str:
        return pd.NA if is_int else None
    s = val_str.strip().replace(",", "").replace("%", "").strip()
    if s in ("-", "", "nan", "None"):
        return pd.NA if is_int else None
    try:
        num = float(s)
        return int(round(num)) if is_int else round(num, 4)
    except ValueError:
        return pd.NA if is_int else None


def transform_basic_content_1(df_raw: pd.DataFrame, scrape_date: str) -> pd.DataFrame:
    """แปลงข้อมูลจาก basic_content_1.csv เป็นตารางคอลัมน์มาตรฐาน"""
    df_raw.columns = df_raw.columns.astype(str).str.strip()
    if "Symbol" not in df_raw.columns or "Content" not in df_raw.columns:
        raise ValueError("ไฟล์ต้นทางต้องมีคอลัมน์ 'Symbol' และ 'Content'")

    records = []
    for _, row in df_raw.iterrows():
        symbol = str(row.get("Symbol", "")).strip()
        content = str(row.get("Content", "")) if pd.notna(row.get("Content")) else ""
        if not symbol or symbol.lower() == "nan":
            continue

        rec = {
            "scrape_date": scrape_date,
            "Symbol": symbol,
        }
        for key, pat in FIELD_PATTERNS.items():
            m = pat.search(content)
            raw_val = m.group(1) if m else None
            raw_dt = m.group(2) if m else None
            rec[key] = parse_number(raw_val, is_int=(key == "minor_shareholders"))
            rec[f"{key}_date"] = parse_thai_date(raw_dt)

        records.append(rec)

    df_clean = pd.DataFrame(records, columns=OUTPUT_COLUMNS)
    df_clean["minor_shareholders"] = df_clean["minor_shareholders"].astype("Int64")
    return df_clean


def append_to_history(df_new: pd.DataFrame, output_csv: Path) -> pd.DataFrame:
    """เขียนต่อท้ายไฟล์ประวัติเดิมโดยไม่ลบข้อมูลเก่า (กันซ้ำเฉพาะวันเดียวกัน)"""
    output_csv.parent.mkdir(parents=True, exist_ok=True)

    if output_csv.exists() and output_csv.stat().st_size > 0:
        df_old = pd.read_csv(output_csv, dtype=str, encoding="utf-8-sig", low_memory=False)
        df_old.columns = df_old.columns.astype(str).str.strip()

        # จัดชนิดข้อมูลให้ตรงกันก่อนรวมตาราง
        for col in OUTPUT_COLUMNS:
            if col not in df_old.columns:
                df_old[col] = None
        df_old = df_old[OUTPUT_COLUMNS]
        df_old["minor_shareholders"] = pd.to_numeric(
            df_old["minor_shareholders"], errors="coerce"
        ).astype("Int64")
        for float_col in ("minor_shareholders_pct", "foreign_holding_pct", "foreign_limit_pct"):
            df_old[float_col] = pd.to_numeric(df_old[float_col], errors="coerce")

        before_rows = len(df_old)
        df_combined = pd.concat([df_old, df_new], ignore_index=True)
        # หากวันเดียวกัน (scrape_date + Symbol) มีการรันซ้ำ ให้ใช้ข้อมูลล่าสุดของวันนั้น
        df_combined = df_combined.drop_duplicates(
            subset=["scrape_date", "Symbol"], keep="last"
        ).reset_index(drop=True)
        print(
            f"📈 ต่อท้ายประวัติสำเร็จ: เดิม {before_rows:,} แถว -> ใหม่ {len(df_combined):,} แถว "
            f"(+{len(df_combined) - before_rows:,} แถว)"
        )
    else:
        df_combined = df_new.drop_duplicates(
            subset=["scrape_date", "Symbol"], keep="last"
        ).reset_index(drop=True)
        print(f"🆕 สร้างไฟล์ประวัติใหม่: {len(df_combined):,} แถว")

    df_combined.to_csv(output_csv, index=False, encoding="utf-8-sig")
    print(f"💾 บันทึกไฟล์เรียบร้อยที่: {output_csv}")
    return df_combined


# ==========================================
# MAIN EXECUTION
# ==========================================


def parse_args():
    parser = argparse.ArgumentParser(
        description="Append cleaned basic_content_1 data to history CSV"
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=DEFAULT_INPUT_CSV,
        help=f"พาธไฟล์ต้นทาง basic_content_1.csv (default: {DEFAULT_INPUT_CSV})",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT_CSV,
        help=f"พาธไฟล์ปลายทางสำหรับเก็บประวัติ (default: {DEFAULT_OUTPUT_CSV})",
    )
    parser.add_argument(
        "--date",
        type=str,
        default="",
        help="กำหนดวันที่ scrape_date เองรูปแบบ YYYY-MM-DD (ค่าเริ่มต้น = วันปัจจุบันเวลาไทย)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    input_path = args.input
    if not input_path.exists() and input_path == DEFAULT_INPUT_CSV and FALLBACK_INPUT_CSV.exists():
        input_path = FALLBACK_INPUT_CSV

    if not input_path.exists():
        raise FileNotFoundError(f"ไม่พบไฟล์ต้นทาง: {input_path}")

    scrape_date = (
        args.date.strip()
        if args.date.strip()
        else datetime.now(ZoneInfo("Asia/Bangkok")).strftime("%Y-%m-%d")
    )

    print(f"🔄 อ่านข้อมูลจาก: {input_path} (scrape_date = {scrape_date})")
    df_raw = pd.read_csv(input_path, dtype=str, encoding="utf-8-sig", low_memory=False)
    df_clean = transform_basic_content_1(df_raw, scrape_date=scrape_date)
    append_to_history(df_clean, output_csv=args.output)
    print("✨ เสร็จสมบูรณ์")


if __name__ == "__main__":
    main()
