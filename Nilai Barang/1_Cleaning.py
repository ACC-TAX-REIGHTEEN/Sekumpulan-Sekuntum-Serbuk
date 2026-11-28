import math
import re
from pathlib import Path

import pandas as pd
from python_calamine import CalamineWorkbook

INPUT_FOLDER = Path(".")
OUTPUT_FOLDER = Path("Hasil Ekstrak")
VALID_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb", ".ods"}
MAX_COL_UNMERGED = 48

TARGET_COLUMNS = [
    "No. Barang",
    "Deskripsi Barang",
    "Biaya Rata-rata",
    "2FIX",
    "GD RSK SOLO BARU",
    "GD SALES KENDARI",
    "GD SALES MAKASAR",
    "GENUK B",
    "GRSK GENUK",
    "GRSK KDR",
    "GRSK MGL",
    "GRSK MKS",
    "GRSK PALU",
    "GRSK PATI",
    "GRSK PWT",
    "GRSK SOLO",
    "GRSK SOLO 2",
    "GRSK TGL",
    "GRSK YY",
    "GSO KDR",
    "GSO MGL",
    "GSO MKS",
    "GSO PALU",
    "GSO PATI",
    "GSO PWT",
    "GSO SMG",
    "GSO SOLO",
    "GSO TEGAL",
    "GSO YGY",
    "GUDANG P",
    "GUDANG RUSAK",
    "GUDANG SO",
    "JOGJA",
    "JOGJA NEW",
    "KENDARI",
    "MAKASAR",
    "MATARAM",
    "MGL",
    "PALU",
    "PATI KUDUS",
    "PURWOKERTO",
    "REPACK MGL",
    "REPACK YY",
    "SOLO",
    "SOLO BARU",
    "TEGAL",
    "TUGU",
]


def normalize_header(value):
    if value is None:
        return ""
    text = str(value).strip().lstrip("'").replace("\r", " ").replace("\n", " ")
    text = re.sub(r"\.\s*", ". ", text)
    text = re.sub(r"\s*-\s*", "-", text)
    text = re.sub(r"\s+", " ", text).strip().upper()
    return text


TARGET_MAP = {normalize_header(col): col for col in TARGET_COLUMNS}


def get_cell(rows, row_idx, col_idx):
    if row_idx < 0 or row_idx >= len(rows):
        return None
    row = rows[row_idx]
    if col_idx < 0 or col_idx >= len(row):
        return None
    return row[col_idx]


def is_empty_value(value):
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    if isinstance(value, str) and not value.strip():
        return True
    return False


def is_numeric_value(value):
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return not math.isnan(value)
    text = str(value).strip().lstrip("'").strip()
    if not text:
        return False
    return bool(re.fullmatch(r"-?\d{1,3}(?:[.,]\d{3})*(?:[.,]\d+)?|-?\d+(?:[.,]\d+)?", text))


def row_has_numeric_data(row, skip_col):
    for col_idx, val in enumerate(row):
        if col_idx == skip_col:
            continue
        if is_numeric_value(val):
            return True
    return False


def is_column_empty(rows, start_row, col_idx, end_row=None):
    limit = len(rows) if end_row is None else min(end_row, len(rows))
    for r in range(start_row, limit):
        if not is_empty_value(get_cell(rows, r, col_idx)):
            return False
    return True


def clean_item_code(value):
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float):
        if math.isnan(value):
            return ""
        if value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, int):
        return str(value)
    return str(value).strip().lstrip("'").strip()


def clean_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    return str(value).strip().lstrip("'").strip()


def parse_number(value):
    if value is None or isinstance(value, bool):
        return 0.0
    if isinstance(value, (int, float)):
        if math.isnan(value):
            return 0.0
        return float(value)
    text = str(value).strip().lstrip("'").strip()
    if not text or text == "-":
        return 0.0
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        parts = text.split(",")
        if len(parts) == 2 and len(parts[1]) <= 2:
            text = text.replace(",", ".")
        else:
            text = text.replace(",", "")
    try:
        return float(text)
    except ValueError:
        return 0.0


def read_sheet_rows(file_path):
    workbook = CalamineWorkbook.from_path(str(file_path))
    sheet = workbook.get_sheet_by_index(0)
    try:
        return sheet.to_python(skip_empty_area=False)
    except TypeError:
        return sheet.to_python()


def find_anchors(rows):
    anchor_targets = {"NO. BARANG", "DESKRIPSI BARANG", "BIAYA RATA-RATA"}
    found = {}
    scan_rows = min(25, len(rows))
    for r in range(scan_rows):
        row = rows[r]
        for c, val in enumerate(row):
            norm = normalize_header(val)
            if norm in anchor_targets and norm not in found:
                found[norm] = (r, c)
    if "NO. BARANG" not in found:
        max_cols = max((len(rows[r]) for r in range(scan_rows)), default=0)
        for c in range(max_cols):
            for r in range(scan_rows - 1):
                part1 = clean_text(get_cell(rows, r, c))
                part2 = clean_text(get_cell(rows, r + 1, c))
                if not part1 or not part2:
                    continue
                for sep in (" ", ""):
                    combined = normalize_header(f"{part1}{sep}{part2}")
                    if combined in anchor_targets and combined not in found:
                        found[combined] = (r + 1, c)
    return found


def match_column_header(rows, header_start, data_start, col_idx):
    parts = []
    for r in range(header_start, data_start):
        val = get_cell(rows, r, col_idx)
        if not is_empty_value(val):
            norm_single = normalize_header(val)
            if norm_single in TARGET_MAP:
                return TARGET_MAP[norm_single], norm_single
            parts.append(clean_text(val))
    if not parts:
        return None, ""
    for sep in (" ", ""):
        joined = normalize_header(sep.join(parts))
        if joined in TARGET_MAP:
            return TARGET_MAP[joined], joined
    return None, normalize_header(" ".join(parts))


def extract_file(file_path):
    rows = read_sheet_rows(file_path)
    if not rows:
        print(f"--> File kosong dilewati: {file_path.name}")
        return None

    anchors = find_anchors(rows)
    if "NO. BARANG" not in anchors:
        print(f"--> Kolom No. Barang tidak ditemukan: {file_path.name}")
        return None

    max_anchor_row = max(r for r, _ in anchors.values())
    header_start = 3 if max_anchor_row >= 3 else 0
    col_no = anchors["NO. BARANG"][1]
    col_desc = anchors["DESKRIPSI BARANG"][1] if "DESKRIPSI BARANG" in anchors else None
    col_biaya = anchors["BIAYA RATA-RATA"][1] if "BIAYA RATA-RATA" in anchors else None

    data_start = max_anchor_row + 1
    while data_start < len(rows):
        val_no = get_cell(rows, data_start, col_no)
        norm_no = normalize_header(val_no)
        if norm_no and norm_no not in {"NO. BARANG", "NO.", "BARANG"}:
            break
        if row_has_numeric_data(rows[data_start], col_no):
            break
        data_start += 1

    total_cols = max((len(r) for r in rows), default=0)
    has_spacer_cols = False
    if col_desc is not None and (col_desc - col_no) > 1:
        has_spacer_cols = True
    elif col_biaya is not None and (col_biaya - col_no) > 2:
        has_spacer_cols = True
    else:
        check_end = min(MAX_COL_UNMERGED, total_cols)
        for c in range(col_no, check_end):
            if is_column_empty(rows, header_start, c):
                has_spacer_cols = True
                break

    col_limit = total_cols if has_spacer_cols else min(MAX_COL_UNMERGED, total_cols)

    col_map = {}
    for c in range(0, col_limit):
        if is_column_empty(rows, header_start, c):
            continue
        matched_name, raw_norm = match_column_header(rows, header_start, data_start, c)
        if matched_name is not None:
            if matched_name not in col_map:
                data_col = c
                if (
                    has_spacer_cols
                    and is_column_empty(rows, data_start, c)
                    and c + 1 < col_limit
                    and is_column_empty(rows, header_start, c + 1, data_start)
                    and not is_column_empty(rows, data_start, c + 1)
                ):
                    data_col = c + 1
                col_map[matched_name] = data_col
        elif has_spacer_cols and "TUGU" in col_map and raw_norm:
            break

    selected_cols = [col for col in TARGET_COLUMNS if col in col_map]
    records = []
    for r in range(data_start, len(rows)):
        no_barang = clean_item_code(get_cell(rows, r, col_map["No. Barang"]))
        if not no_barang or normalize_header(no_barang) == "NO. BARANG":
            continue
        item = {}
        for col_name in selected_cols:
            raw_val = get_cell(rows, r, col_map[col_name])
            if col_name == "No. Barang":
                item[col_name] = no_barang
            elif col_name == "Deskripsi Barang":
                item[col_name] = clean_text(raw_val)
            else:
                item[col_name] = parse_number(raw_val)
        records.append(item)

    return pd.DataFrame(records, columns=selected_cols)


def main():
    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)
    files = sorted(
        p
        for p in INPUT_FOLDER.iterdir()
        if p.is_file()
        and p.suffix.lower() in VALID_EXTENSIONS
        and not p.name.startswith("~$")
    )

    if not files:
        print("--> Tidak ada file Excel yang ditemukan.")
        input("Tekan enter untuk keluar...")
        return

    for file_path in files:
        print(f"--> Memproses: {file_path.name}")
        try:
            df = extract_file(file_path)
            if df is None or df.empty:
                print(f"--> Tidak ada data valid pada: {file_path.name}")
                continue
            out_path = OUTPUT_FOLDER / f"{file_path.stem}.xlsx"
            df.to_excel(out_path, index=False)
            print(f"--> Tersimpan ({len(df)} baris, {len(df.columns)} kolom): {out_path}")
        except Exception as err:
            print(f"--> Gagal memproses {file_path.name}: {err}")

    print("--> Ekstraksi selesai.")
    input("Tekan enter untuk keluar...")


if __name__ == "__main__":
    main()