from __future__ import annotations

import argparse
import csv
import os
import re
import sqlite3
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from xlsx_utils import (
    clean_text,
    find_sheet_path,
    forward_fill,
    idx_to_col,
    iter_sparse_rows,
    load_sheet_rows,
    sheet_paths,
    to_int_count,
)

MDC_NAMES = {
    "01": "神経系疾患",
    "02": "眼科系疾患",
    "03": "耳鼻咽喉科系疾患",
    "04": "呼吸器系疾患",
    "05": "循環器系疾患",
    "06": "消化器系疾患、肝臓・胆道・膵臓疾患",
    "07": "筋骨格系疾患",
    "08": "皮膚・皮下組織の疾患",
    "09": "乳房の疾患",
    "10": "内分泌・栄養・代謝に関する疾患",
    "11": "腎・尿路系疾患及び男性生殖器系疾患",
    "12": "女性生殖器系疾患及び産褥期疾患・異常妊娠分娩",
    "13": "血液・造血器・免疫臓器の疾患",
    "14": "新生児疾患、先天性奇形",
    "15": "小児疾患",
    "16": "外傷・熱傷・中毒",
    "17": "精神疾患",
    "18": "その他",
}

FacilityMeta = Dict[str, Any]


def normalize_code(value: Any) -> str:
    return clean_text(value).upper().replace("－", "-").replace("ー", "-")


def parse_mdc_code_from_headers(header_row: List[Optional[str]], fallback: str = "06") -> str:
    for value in header_row:
        text = clean_text(value)
        if re.fullmatch(r"\d{6}", text):
            return text[:2]
    return fallback.zfill(2)


def to_int_or_none(value: Any) -> Optional[int]:
    if value in (None, "", "-"):
        return None
    try:
        return int(round(float(str(value).replace(",", ""))))
    except ValueError:
        return None


def init_db(conn: sqlite3.Connection) -> None:
    conn.executescript(
        """
        PRAGMA journal_mode=WAL;

        DROP TABLE IF EXISTS metadata;
        DROP TABLE IF EXISTS facilities;
        DROP TABLE IF EXISTS dpc_master;
        DROP TABLE IF EXISTS kcode_mapping;
        DROP TABLE IF EXISTS case_counts;

        CREATE TABLE metadata (
            key TEXT PRIMARY KEY,
            value TEXT
        );

        CREATE TABLE facilities (
            year INTEGER NOT NULL,
            facility_code TEXT NOT NULL,
            facility_seq TEXT,
            city_code TEXT,
            prefecture TEXT DEFAULT '未設定',
            facility_name TEXT NOT NULL,
            hospital_type TEXT,
            dpc_beds INTEGER,
            dpc_basic_fee TEXT,
            dpc_bed_ratio REAL,
            rehab_beds INTEGER,
            community_care_beds INTEGER,
            community_medical_beds INTEGER,
            psychiatric_beds INTEGER,
            long_term_care_beds INTEGER,
            tuberculosis_beds INTEGER,
            total_beds INTEGER,
            submission_months INTEGER,
            source_file TEXT,
            PRIMARY KEY (year, facility_code)
        );

        CREATE TABLE dpc_master (
            year INTEGER NOT NULL,
            mdc_code TEXT NOT NULL,
            mdc_name TEXT,
            classification_code TEXT NOT NULL,
            dpc_code TEXT NOT NULL,
            disease_name TEXT NOT NULL,
            PRIMARY KEY (year, mdc_code, classification_code)
        );

        CREATE TABLE kcode_mapping (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year INTEGER NOT NULL,
            mdc_code TEXT NOT NULL,
            mdc_name TEXT,
            classification_code TEXT NOT NULL,
            dpc_code TEXT NOT NULL,
            disease_name TEXT,
            surgery_flag TEXT,
            mapped_branch_code TEXT NOT NULL,
            k_code TEXT NOT NULL,
            k_name TEXT,
            source_sheet TEXT,
            source_row INTEGER
        );

        CREATE TABLE case_counts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year INTEGER NOT NULL,
            mdc_code TEXT NOT NULL,
            mdc_name TEXT,
            dpc_code TEXT NOT NULL,
            disease_name TEXT,
            facility_code TEXT NOT NULL,
            facility_seq TEXT,
            facility_name TEXT NOT NULL,
            prefecture TEXT DEFAULT '未設定',
            aggregation_type TEXT NOT NULL,
            branch_code TEXT NOT NULL,
            branch_name TEXT,
            metric TEXT NOT NULL,
            case_count INTEGER NOT NULL,
            source_file TEXT,
            source_sheet TEXT,
            source_col TEXT
        );

        CREATE INDEX idx_facilities_prefecture ON facilities(year, prefecture);
        CREATE INDEX idx_facilities_name ON facilities(year, facility_name);
        CREATE INDEX idx_case_counts_search ON case_counts(year, mdc_code, dpc_code, branch_code, case_count DESC);
        CREATE INDEX idx_case_counts_facility ON case_counts(year, facility_name);
        CREATE INDEX idx_case_counts_disease ON case_counts(year, disease_name);
        CREATE INDEX idx_kcode_mapping_kcode ON kcode_mapping(year, k_code);
        CREATE INDEX idx_kcode_mapping_join ON kcode_mapping(year, mdc_code, dpc_code, mapped_branch_code);
        """
    )


def empty_meta(facility_code: str = "", facility_seq: str = "", facility_name: str = "") -> FacilityMeta:
    return {
        "facility_code": facility_code,
        "facility_seq": facility_seq,
        "city_code": "",
        "prefecture": "未設定",
        "facility_name": facility_name,
        "hospital_type": "",
        "dpc_beds": None,
        "dpc_basic_fee": "",
        "dpc_bed_ratio": None,
        "rehab_beds": None,
        "community_care_beds": None,
        "community_medical_beds": None,
        "psychiatric_beds": None,
        "long_term_care_beds": None,
        "tuberculosis_beds": None,
        "total_beds": None,
        "submission_months": None,
        "source_file": "",
    }


def load_prefecture_map(csv_path: Optional[str]) -> Dict[str, FacilityMeta]:
    """Load optional CSV. Supports at least facility_code,prefecture and optionally bed columns."""
    mapping: Dict[str, FacilityMeta] = {}
    if not csv_path or not os.path.exists(csv_path):
        return mapping

    # Excel may save CSV as CP932. Try UTF-8 first, then CP932.
    last_error: Optional[Exception] = None
    for encoding in ("utf-8-sig", "cp932"):
        try:
            with open(csv_path, newline="", encoding=encoding) as f:
                reader = csv.DictReader(f)
                for row in reader:
                    code = clean_text(row.get("facility_code") or row.get("告示番号") or row.get("告示番号\n※1"))
                    if not code:
                        continue
                    meta = empty_meta(code)
                    meta["facility_name"] = clean_text(row.get("facility_name") or row.get("施設名"))
                    meta["prefecture"] = clean_text(row.get("prefecture") or row.get("都道府県") or row.get("都道\n府県")) or "未設定"
                    meta["hospital_type"] = clean_text(row.get("hospital_type") or row.get("病院類型"))
                    meta["dpc_beds"] = to_int_or_none(row.get("dpc_beds") or row.get("DPC算定病床数"))
                    meta["total_beds"] = to_int_or_none(row.get("total_beds") or row.get("病床総数"))
                    meta["source_file"] = os.path.basename(csv_path)
                    mapping[code] = meta
            return mapping
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    if last_error:
        raise last_error
    return mapping


def normalize_header(value: Any) -> str:
    text = clean_text(value)
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"※\d+", "", text)
    return text


def find_col(header_map: Dict[str, int], *candidates: str) -> Optional[int]:
    normalized_candidates = [normalize_header(c) for c in candidates]
    for cand in normalized_candidates:
        if cand in header_map:
            return header_map[cand]
    for key, idx in header_map.items():
        if any(cand and cand in key for cand in normalized_candidates):
            return idx
    return None


def get_by_col(vals: Dict[int, Optional[str]], col: Optional[int]) -> Optional[str]:
    if col is None:
        return None
    return vals.get(col)


def load_facility_overview(xlsx_path: Optional[str]) -> Dict[str, FacilityMeta]:
    """Load MHLW facility overview workbook.

    Column positions differ by year. This parser maps columns dynamically from the
    header row, so it supports both older facility overview files and R6 files
    that include 地域包括医療病棟入院料病床数.
    """
    mapping: Dict[str, FacilityMeta] = {}
    if not xlsx_path or not os.path.exists(xlsx_path):
        return mapping

    with zipfile.ZipFile(xlsx_path) as z:
        sheet_name, sheet_path = find_sheet_path(z, "施設概要")

    rows = list(iter_sparse_rows(xlsx_path, sheet_path))
    if not rows:
        return mapping

    header_vals = rows[0][1]
    header_map = {normalize_header(v): c for c, v in header_vals.items() if clean_text(v)}
    cols = {
        "facility_code": find_col(header_map, "告示番号"),
        "facility_seq": find_col(header_map, "通番"),
        "city_code": find_col(header_map, "市町村番号"),
        "prefecture": find_col(header_map, "都道府県", "都道\n府県"),
        "facility_name": find_col(header_map, "施設名"),
        "hospital_type": find_col(header_map, "病院類型"),
        "dpc_beds": find_col(header_map, "DPC算定病床数"),
        "dpc_basic_fee": find_col(header_map, "DPC算定病床の入院基本料"),
        "dpc_bed_ratio": find_col(header_map, "DPC算定病床割合"),
        "rehab_beds": find_col(header_map, "回復期リハビリテーション病棟入院料等病床数", "回復期リハビリテーション病棟"),
        "community_care_beds": find_col(header_map, "地域包括ケア病棟入院料病床数", "地域包括ケア病棟"),
        "community_medical_beds": find_col(header_map, "地域包括医療病棟入院料病床数", "地域包括医療病棟"),
        "psychiatric_beds": find_col(header_map, "精神病床数"),
        "long_term_care_beds": find_col(header_map, "療養病床数"),
        "tuberculosis_beds": find_col(header_map, "結核病床数"),
        "total_beds": find_col(header_map, "病床総数"),
        "submission_months": find_col(header_map, "提出月数"),
    }

    for excel_row, vals in rows[1:]:
        facility_code = clean_text(get_by_col(vals, cols["facility_code"]))
        facility_name = clean_text(get_by_col(vals, cols["facility_name"]))
        if not facility_code or not facility_name:
            continue
        meta = empty_meta(
            facility_code,
            clean_text(get_by_col(vals, cols["facility_seq"])),
            facility_name,
        )
        meta["city_code"] = clean_text(get_by_col(vals, cols["city_code"]))
        meta["prefecture"] = clean_text(get_by_col(vals, cols["prefecture"])) or "未設定"
        meta["hospital_type"] = clean_text(get_by_col(vals, cols["hospital_type"]))
        meta["dpc_beds"] = to_int_or_none(get_by_col(vals, cols["dpc_beds"]))
        meta["dpc_basic_fee"] = clean_text(get_by_col(vals, cols["dpc_basic_fee"]))
        try:
            ratio_val = get_by_col(vals, cols["dpc_bed_ratio"])
            meta["dpc_bed_ratio"] = float(str(ratio_val)) if ratio_val not in (None, "") else None
        except ValueError:
            meta["dpc_bed_ratio"] = None
        meta["rehab_beds"] = to_int_or_none(get_by_col(vals, cols["rehab_beds"]))
        meta["community_care_beds"] = to_int_or_none(get_by_col(vals, cols["community_care_beds"]))
        meta["community_medical_beds"] = to_int_or_none(get_by_col(vals, cols["community_medical_beds"]))
        meta["psychiatric_beds"] = to_int_or_none(get_by_col(vals, cols["psychiatric_beds"]))
        meta["long_term_care_beds"] = to_int_or_none(get_by_col(vals, cols["long_term_care_beds"]))
        meta["tuberculosis_beds"] = to_int_or_none(get_by_col(vals, cols["tuberculosis_beds"]))
        meta["total_beds"] = to_int_or_none(get_by_col(vals, cols["total_beds"]))
        meta["submission_months"] = to_int_or_none(get_by_col(vals, cols["submission_months"]))
        meta["source_file"] = os.path.basename(xlsx_path)
        mapping[facility_code] = meta
    return mapping

def merge_facility_maps(*maps: Dict[str, FacilityMeta]) -> Dict[str, FacilityMeta]:
    """Later maps override earlier maps when values are non-empty."""
    merged: Dict[str, FacilityMeta] = {}
    for m in maps:
        for code, meta in m.items():
            base = merged.get(code, empty_meta(code))
            for k, v in meta.items():
                if v not in (None, "", "未設定") or k == "prefecture":
                    base[k] = v
            merged[code] = base
    return merged


def import_facilities_from_overview(conn: sqlite3.Connection, year: int, facility_map: Dict[str, FacilityMeta]) -> None:
    rows = []
    for code, meta in facility_map.items():
        rows.append(
            (
                year,
                code,
                meta.get("facility_seq") or "",
                meta.get("city_code") or "",
                meta.get("prefecture") or "未設定",
                meta.get("facility_name") or "",
                meta.get("hospital_type") or "",
                meta.get("dpc_beds"),
                meta.get("dpc_basic_fee") or "",
                meta.get("dpc_bed_ratio"),
                meta.get("rehab_beds"),
                meta.get("community_care_beds"),
                meta.get("community_medical_beds"),
                meta.get("psychiatric_beds"),
                meta.get("long_term_care_beds"),
                meta.get("tuberculosis_beds"),
                meta.get("total_beds"),
                meta.get("submission_months"),
                meta.get("source_file") or "",
            )
        )
    conn.executemany(
        """
        INSERT OR REPLACE INTO facilities (
            year, facility_code, facility_seq, city_code, prefecture, facility_name,
            hospital_type, dpc_beds, dpc_basic_fee, dpc_bed_ratio, rehab_beds,
            community_care_beds, community_medical_beds, psychiatric_beds, long_term_care_beds,
            tuberculosis_beds, total_beds, submission_months, source_file
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        rows,
    )
    conn.commit()
    conn.execute("INSERT OR REPLACE INTO metadata VALUES (?, ?)", ("facility_overview_rows", str(len(rows))))
    conn.commit()


def upsert_facility_from_case(conn: sqlite3.Connection, year: int, facility_code: str, facility_seq: str, facility_name: str, meta: FacilityMeta, source_file: str) -> None:
    # Keep rich facility overview values if already imported, but add missing facility records from case file.
    conn.execute(
        """
        INSERT INTO facilities (
            year, facility_code, facility_seq, city_code, prefecture, facility_name,
            hospital_type, dpc_beds, dpc_basic_fee, dpc_bed_ratio, rehab_beds,
            community_care_beds, community_medical_beds, psychiatric_beds, long_term_care_beds,
            tuberculosis_beds, total_beds, submission_months, source_file
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(year, facility_code) DO UPDATE SET
            facility_seq = COALESCE(NULLIF(excluded.facility_seq, ''), facilities.facility_seq),
            facility_name = COALESCE(NULLIF(excluded.facility_name, ''), facilities.facility_name),
            prefecture = CASE WHEN facilities.prefecture IS NULL OR facilities.prefecture = '未設定' THEN excluded.prefecture ELSE facilities.prefecture END,
            source_file = CASE WHEN facilities.source_file IS NULL OR facilities.source_file = '' THEN excluded.source_file ELSE facilities.source_file END
        """,
        (
            year,
            facility_code,
            meta.get("facility_seq") or facility_seq,
            meta.get("city_code") or "",
            meta.get("prefecture") or "未設定",
            meta.get("facility_name") or facility_name,
            meta.get("hospital_type") or "",
            meta.get("dpc_beds"),
            meta.get("dpc_basic_fee") or "",
            meta.get("dpc_bed_ratio"),
            meta.get("rehab_beds"),
            meta.get("community_care_beds"),
            meta.get("community_medical_beds"),
            meta.get("psychiatric_beds"),
            meta.get("long_term_care_beds"),
            meta.get("tuberculosis_beds"),
            meta.get("total_beds"),
            meta.get("submission_months"),
            meta.get("source_file") or os.path.basename(source_file),
        ),
    )


def import_mdc_surgery(conn: sqlite3.Connection, xlsx_path: str, year: int, mdc_fallback: str, facility_map: Dict[str, FacilityMeta]) -> None:
    with zipfile.ZipFile(xlsx_path) as z:
        sheet_name, sheet_path = find_sheet_path(z, "MDC")
    sparse = list(iter_sparse_rows(xlsx_path, sheet_path))
    if len(sparse) < 5:
        raise ValueError("MDC surgery file has too few rows.")

    max_col = max(c for _, vals in sparse for c in vals)
    header = [[None] * (max_col + 1) for _ in range(4)]
    data_rows: List[Tuple[int, Dict[int, Optional[str]]]] = []
    for r, vals in sparse:
        if r < 4:
            for c, v in vals.items():
                header[r][c] = v
        else:
            data_rows.append((r, vals))

    mdc_code = parse_mdc_code_from_headers(header[0], mdc_fallback)
    mdc_name = MDC_NAMES.get(mdc_code, f"MDC{mdc_code}")

    dpc_codes = forward_fill(header[0])
    diseases = forward_fill(header[1])
    metrics = forward_fill(header[2])
    branch_codes = header[3]

    count_columns = []
    for c in range(3, max_col + 1):
        dpc_code = clean_text(dpc_codes[c])
        disease_name = clean_text(diseases[c])
        metric = clean_text(metrics[c])
        branch = clean_text(branch_codes[c])
        if re.fullmatch(r"\d{6}", dpc_code) and metric == "件数" and branch:
            count_columns.append((c, dpc_code, disease_name, branch))

    facilities_seen = set()
    case_rows = []
    for _r, vals in data_rows:
        facility_code = clean_text(vals.get(0))
        facility_seq = clean_text(vals.get(1))
        facility_name = clean_text(vals.get(2))
        if not facility_code or not facility_name:
            continue
        meta = facility_map.get(facility_code, empty_meta(facility_code, facility_seq, facility_name))
        pref = meta.get("prefecture") or "未設定"
        if facility_code not in facilities_seen:
            upsert_facility_from_case(conn, year, facility_code, facility_seq, facility_name, meta, xlsx_path)
            facilities_seen.add(facility_code)
        for c, dpc_code, disease_name, branch in count_columns:
            count = to_int_count(vals.get(c))
            if count is None:
                continue
            case_rows.append(
                (
                    year,
                    mdc_code,
                    mdc_name,
                    dpc_code,
                    disease_name,
                    facility_code,
                    facility_seq,
                    facility_name,
                    pref,
                    "surgery",
                    branch,
                    f"手術分類 {branch}",
                    "件数",
                    count,
                    os.path.basename(xlsx_path),
                    sheet_name,
                    idx_to_col(c),
                )
            )

    conn.executemany(
        """
        INSERT INTO case_counts (
            year, mdc_code, mdc_name, dpc_code, disease_name,
            facility_code, facility_seq, facility_name, prefecture,
            aggregation_type, branch_code, branch_name, metric, case_count,
            source_file, source_sheet, source_col
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        case_rows,
    )
    conn.commit()
    conn.execute("INSERT OR REPLACE INTO metadata VALUES (?, ?)", ("mdc_surgery_rows", str(len(case_rows))))
    conn.execute("INSERT OR REPLACE INTO metadata VALUES (?, ?)", ("facility_count_in_case_file", str(len(facilities_seen))))
    conn.commit()


def import_dpc_master(conn: sqlite3.Connection, fee_table_path: str, year: int) -> Dict[Tuple[str, str], str]:
    _, rows = load_sheet_rows(fee_table_path, "分類名称")
    disease_by_key: Dict[Tuple[str, str], str] = {}
    insert_rows = []
    for _i, row in enumerate(rows[2:], start=3):
        if len(row) < 3:
            continue
        mdc = clean_text(row[0]).zfill(2)
        classification = clean_text(row[1]).zfill(4)
        disease = clean_text(row[2])
        if not mdc or not classification or not disease:
            continue
        dpc_code = mdc + classification
        mdc_name = MDC_NAMES.get(mdc, f"MDC{mdc}")
        disease_by_key[(mdc, classification)] = disease
        insert_rows.append((year, mdc, mdc_name, classification, dpc_code, disease))
    conn.executemany(
        "INSERT OR REPLACE INTO dpc_master VALUES (?, ?, ?, ?, ?, ?)",
        insert_rows,
    )
    conn.commit()
    return disease_by_key


def import_kcode_mapping(conn: sqlite3.Connection, fee_table_path: str, year: int, disease_by_key: Dict[Tuple[str, str], str]) -> None:
    _, rows = load_sheet_rows(fee_table_path, "６）手術")
    insert_rows = []
    # Sheet 6 columns:
    # 0 MDC, 1 classification, 3 surgery flag, 5 mapped branch code,
    # 6/7 name/code, 8/9, 10/11, 12/13, 14/15.
    name_code_pairs = [(6, 7), (8, 9), (10, 11), (12, 13), (14, 15)]
    for excel_row, row in enumerate(rows[2:], start=3):
        if len(row) < 8:
            continue
        mdc = clean_text(row[0]).zfill(2)
        classification = clean_text(row[1]).zfill(4)
        surgery_flag = clean_text(row[3])
        branch = clean_text(row[5])
        if not mdc or not classification or not branch:
            continue
        dpc_code = mdc + classification
        disease = disease_by_key.get((mdc, classification), "")
        mdc_name = MDC_NAMES.get(mdc, f"MDC{mdc}")
        for name_col, code_col in name_code_pairs:
            if code_col >= len(row):
                continue
            k_code = normalize_code(row[code_col])
            k_name = clean_text(row[name_col]) if name_col < len(row) else ""
            if not k_code or k_code.startswith("KKK"):
                continue
            insert_rows.append(
                (
                    year,
                    mdc,
                    mdc_name,
                    classification,
                    dpc_code,
                    disease,
                    surgery_flag,
                    branch,
                    k_code,
                    k_name,
                    "６）手術",
                    excel_row,
                )
            )
    conn.executemany(
        """
        INSERT INTO kcode_mapping (
            year, mdc_code, mdc_name, classification_code, dpc_code, disease_name,
            surgery_flag, mapped_branch_code, k_code, k_name, source_sheet, source_row
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        insert_rows,
    )
    conn.commit()
    conn.execute("INSERT OR REPLACE INTO metadata VALUES (?, ?)", ("kcode_mapping_rows", str(len(insert_rows))))
    conn.commit()


def export_facility_map_csv(facility_map: Dict[str, FacilityMeta], out_path: str) -> None:
    if not facility_map:
        return
    fieldnames = [
        "facility_code",
        "facility_seq",
        "city_code",
        "prefecture",
        "facility_name",
        "hospital_type",
        "dpc_beds",
        "total_beds",
        "submission_months",
    ]
    with open(out_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for code in sorted(facility_map):
            meta = facility_map[code]
            writer.writerow({key: meta.get(key) for key in fieldnames})


def main() -> None:
    parser = argparse.ArgumentParser(description="Build SQLite DB for DPC facility case search tool.")
    parser.add_argument("--mdc-surgery", required=True, help="Path to MDC disease-by-surgery Excel file.")
    parser.add_argument("--fee-table", required=True, help="Path to DPC electronic fee table Excel file.")
    parser.add_argument("--year", type=int, default=2024)
    parser.add_argument("--mdc", default="06")
    parser.add_argument("--prefecture-map", default=None, help="Optional CSV with facility_code,prefecture,dpc_beds,total_beds.")
    parser.add_argument("--facility-overview", default=None, help="Optional MHLW facility overview Excel file.")
    parser.add_argument("--export-facility-map", default=None, help="Optional output CSV path for facility master extracted from facility overview.")
    parser.add_argument("--out", default="dpc_search.sqlite")
    args = parser.parse_args()

    out_path = Path(args.out)
    if out_path.exists():
        out_path.unlink()
    conn = sqlite3.connect(out_path)
    init_db(conn)
    conn.execute("INSERT OR REPLACE INTO metadata VALUES (?, ?)", ("year", str(args.year)))
    conn.execute("INSERT OR REPLACE INTO metadata VALUES (?, ?)", ("scope", "MDC06試作版 / DB設計は全MDC対応"))
    conn.execute("INSERT OR REPLACE INTO metadata VALUES (?, ?)", ("note", "Kコード検索はKコード単独ではなく、Kコードを含むDPC手術分類グループ件数を返します。"))

    overview_map = load_facility_overview(args.facility_overview)
    csv_map = load_prefecture_map(args.prefecture_map)
    facility_map = merge_facility_maps(overview_map, csv_map)
    if args.export_facility_map:
        export_facility_map_csv(facility_map, args.export_facility_map)

    if facility_map:
        import_facilities_from_overview(conn, args.year, facility_map)

    disease_by_key = import_dpc_master(conn, args.fee_table, args.year)
    import_kcode_mapping(conn, args.fee_table, args.year, disease_by_key)
    import_mdc_surgery(conn, args.mdc_surgery, args.year, args.mdc, facility_map)
    conn.close()
    print(f"Created {out_path}")
    print(f"Facility master rows: {len(facility_map)}")


if __name__ == "__main__":
    main()
