import configparser
import difflib
import os
import re
import sys
import warnings
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=UserWarning)
warnings.filterwarnings("ignore", category=FutureWarning)


def col_letter_to_index(letter: str) -> int:
    idx = 0
    for ch in letter.strip().upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def parse_col_spec(spec: str) -> Tuple[str, Optional[int], Optional[str]]:
    cleaned = spec.strip()
    match = re.match(r"^(.*?)\s*\(([A-Za-z]+)\)\s*$", cleaned)
    if match:
        label = match.group(1).strip()
        col_letter = match.group(2).strip().upper()
        return label, col_letter_to_index(col_letter), col_letter
    return cleaned, None, None


def clean_text(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, (int, float)):
        if float(val).is_integer():
            return str(int(val))
        return str(val).strip()
    text = str(val).strip()
    if text.lower() in {"nan", "none", "nat"}:
        return ""
    return text


def normalize_ic_code(code: str) -> str:
    return re.sub(r"\s+", "", clean_text(code)).upper()


def norm_no_space(text: str) -> str:
    return re.sub(r"\s+", "", text.upper())


def norm_alnum(text: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", text.upper())


def norm_tokens(text: str) -> List[str]:
    return [t for t in re.split(r"[^A-Z0-9]+", text.upper()) if t]


def parse_numeric_value(val: Any) -> float:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)

    s = str(val).strip()
    if not s or s in {"-", "—", "–", "nan", "None", "#N/A", "#REF!", "#VALUE!"}:
        return 0.0

    s = re.sub(r"[^\d,.\-]", "", s)
    if not s or s == "-":
        return 0.0

    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3):
            s = s.replace(".", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")

    try:
        return float(s)
    except ValueError:
        return 0.0


def get_excel_engines(filepath: Path) -> List[str]:
    ext = filepath.suffix.lower()
    if ext == ".xls":
        return ["calamine", "xlrd"]
    return ["calamine", "openpyxl"]


def list_excel_sheets(filepath: Path) -> Tuple[List[str], str]:
    last_err = None
    for engine in get_excel_engines(filepath):
        try:
            with pd.ExcelFile(filepath, engine=engine) as xf:
                return list(xf.sheet_names), engine
        except Exception as exc:
            last_err = exc
    raise RuntimeError(
        f"Gagal membuka '{filepath.name}'. Pastikan library 'python-calamine', "
        f"'openpyxl', dan/atau 'xlrd' terpasang. Detail: {last_err}"
    )


def read_excel_raw(filepath: Path, sheet_name: str, preferred_engine: Optional[str] = None) -> pd.DataFrame:
    engines = get_excel_engines(filepath)
    if preferred_engine and preferred_engine in engines:
        engines = [preferred_engine] + [e for e in engines if e != preferred_engine]

    last_err = None
    for engine in engines:
        try:
            try:
                return pd.read_excel(
                    filepath, sheet_name=sheet_name, header=None, dtype=object, engine=engine
                )
            except TypeError:
                return pd.read_excel(
                    filepath, sheet_name=sheet_name, header=None, engine=engine
                )
        except Exception as exc:
            last_err = exc
    raise RuntimeError(f"Gagal membaca sheet '{sheet_name}' di '{filepath.name}': {last_err}")


def resolve_sheet_name(target: str, available_sheets: List[str]) -> Optional[str]:
    if target in available_sheets:
        return target
    target_norm = target.strip().lower()
    for name in available_sheets:
        if name.strip().lower() == target_norm:
            return name
    return None


def load_config(config_path: Path) -> Dict[str, Any]:
    if not config_path.exists():
        raise FileNotFoundError(f"File konfigurasi tidak ditemukan: {config_path}")

    parser = configparser.ConfigParser(inline_comment_prefixes=("#", ";"))
    parser.read(config_path, encoding="utf-8")

    file_order = parser.get("FILE_ORDER", "file_order").strip()

    pricelist_files = []
    if parser.has_section("FILE_PRICELIST"):
        items = []
        for k, v in parser.items("FILE_PRICELIST"):
            m = re.match(r"file_pricelist_(\d+)$", k.strip().lower())
            if m:
                items.append((int(m.group(1)), v.strip()))
        pricelist_files = [val for _, val in sorted(items)]

    order_sheets = []
    if parser.has_section("SHEET_ORDER"):
        indices = sorted(
            {
                int(m.group(1))
                for k in parser.options("SHEET_ORDER")
                if (m := re.match(r"sheet_order_(\d+)$", k.strip().lower()))
            }
        )
        for idx in indices:
            order_sheets.append(
                {
                    "index": idx,
                    "sheet_name": parser.get("SHEET_ORDER", f"sheet_order_{idx}").strip(),
                    "code_spec": parse_col_spec(
                        parser.get("SHEET_ORDER", f"sheet_order_code_col_{idx}")
                    ),
                    "desc_spec": parse_col_spec(
                        parser.get("SHEET_ORDER", f"sheet_order_desc_col_{idx}")
                    ),
                    "value_spec": parse_col_spec(
                        parser.get("SHEET_ORDER", f"sheet_order_value_col_{idx}")
                    ),
                }
            )

    pricelist_sheets = []
    if parser.has_section("SHEET_PRICELIST"):
        indices = sorted(
            {
                int(m.group(1))
                for k in parser.options("SHEET_PRICELIST")
                if (m := re.match(r"sheet_pricelist_(\d+)$", k.strip().lower()))
            }
        )
        for idx in indices:
            pricelist_sheets.append(
                {
                    "index": idx,
                    "sheet_name": parser.get("SHEET_PRICELIST", f"sheet_pricelist_{idx}").strip(),
                    "code_spec": parse_col_spec(
                        parser.get("SHEET_PRICELIST", f"sheet_pricelist_code_col_{idx}")
                    ),
                    "desc_spec": parse_col_spec(
                        parser.get("SHEET_PRICELIST", f"sheet_pricelist_desc_col_{idx}")
                    ),
                }
            )

    return {
        "file_order": file_order,
        "pricelist_files": pricelist_files,
        "order_sheets": order_sheets,
        "pricelist_sheets": pricelist_sheets,
    }


def _label_matches_cell(label: str, cell_val: Any) -> bool:
    c = re.sub(r"[\s.]+", " ", clean_text(cell_val)).strip().lower()
    l = re.sub(r"[\s.]+", " ", label).strip().lower()
    if not c or not l:
        return False
    return l == c or l in c or c in l


def detect_header_and_columns(
    df: pd.DataFrame,
    code_spec: Tuple[str, Optional[int], Optional[str]],
    desc_spec: Tuple[str, Optional[int], Optional[str]],
    value_spec: Optional[Tuple[str, Optional[int], Optional[str]]] = None,
    max_scan_rows: int = 30,
) -> Tuple[int, int, int, Optional[int]]:
    code_label, code_idx, _ = code_spec
    desc_label, desc_idx, _ = desc_spec
    val_label, val_idx, _ = value_spec if value_spec else ("", None, None)

    n_rows = min(max_scan_rows, len(df))
    n_cols = df.shape[1]

    best_row = 0
    best_score = -1
    best_resolved = (code_idx, desc_idx, val_idx)

    for r in range(n_rows):
        row_vals = df.iloc[r].tolist()
        score = 0
        c_res, d_res, v_res = code_idx, desc_idx, val_idx

        if c_res is not None and c_res < n_cols:
            if _label_matches_cell(code_label, row_vals[c_res]):
                score += 4
        else:
            for j, cell in enumerate(row_vals):
                if _label_matches_cell(code_label, cell):
                    c_res = j
                    score += 4
                    break

        if d_res is not None and d_res < n_cols:
            if _label_matches_cell(desc_label, row_vals[d_res]):
                score += 4
        else:
            for j, cell in enumerate(row_vals):
                if _label_matches_cell(desc_label, cell):
                    d_res = j
                    score += 4
                    break

        if value_spec:
            if v_res is not None and v_res < n_cols:
                if _label_matches_cell(val_label, row_vals[v_res]):
                    score += 2
            else:
                for j, cell in enumerate(row_vals):
                    if _label_matches_cell(val_label, cell):
                        v_res = j
                        score += 2
                        break

        if score >= best_score and score > 0:
            best_score = score
            best_row = r
            best_resolved = (c_res, d_res, v_res)

    final_code, final_desc, final_val = best_resolved

    if final_desc is None:
        for r in range(max(0, best_row - 2), min(n_rows, best_row + 3)):
            for j, cell in enumerate(df.iloc[r].tolist()):
                if _label_matches_cell(desc_label, cell):
                    final_desc = j
                    break
            if final_desc is not None:
                break

    if final_code is None or final_desc is None:
        raise ValueError(
            f"Kolom tidak dapat dideteksi otomatis (code={code_spec[0]}->{final_code}, "
            f"desc={desc_spec[0]}->{final_desc}). Mohon cek huruf kolom di config.conf."
        )

    return best_row, final_code, final_desc, final_val


def is_ignorable_code(code_text: str, code_label: str) -> bool:
    low = code_text.strip().lower()
    if not low:
        return True
    if low == code_label.strip().lower():
        return True
    if low in {"total", "grand total", "sub total", "subtotal", "ic code"}:
        return True
    if low.startswith(("total ", "grand total", "note")):
        return True
    return False


def load_master_pricelist(
    base_dir: Path, config: Dict[str, Any]
) -> Tuple[Dict[str, List[Dict[str, Any]]], List[Dict[str, Any]], List[str]]:
    warnings_log: List[str] = []
    file_sheet_map: Dict[Path, Tuple[List[str], str]] = {}

    for fname in config["pricelist_files"]:
        fpath = base_dir / fname
        if not fpath.exists():
            warnings_log.append(f"File pricelist tidak ditemukan: {fname}")
            continue
        sheets, engine = list_excel_sheets(fpath)
        file_sheet_map[fpath] = (sheets, engine)

    master_by_ic: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    all_master_records: List[Dict[str, Any]] = []

    for ps in config["pricelist_sheets"]:
        target_sheet = ps["sheet_name"]
        found_locations = []
        for fpath, (sheets, engine) in file_sheet_map.items():
            matched = resolve_sheet_name(target_sheet, sheets)
            if matched:
                found_locations.append((fpath, matched, engine))

        if not found_locations:
            warnings_log.append(
                f"Sheet pricelist '{target_sheet}' tidak ditemukan di file pricelist mana pun."
            )
            continue

        for fpath, actual_sheet, engine in found_locations:
            df = read_excel_raw(fpath, actual_sheet, preferred_engine=engine)
            header_row, code_idx, desc_idx, _ = detect_header_and_columns(
                df, ps["code_spec"], ps["desc_spec"]
            )
            code_label = ps["code_spec"][0]
            n_cols = df.shape[1]

            count_loaded = 0
            for r in range(header_row + 1, len(df)):
                raw_code = clean_text(df.iat[r, code_idx]) if code_idx < n_cols else ""
                raw_desc = clean_text(df.iat[r, desc_idx]) if desc_idx < n_cols else ""

                if is_ignorable_code(raw_code, code_label):
                    continue
                if not raw_desc:
                    continue

                norm_ic = normalize_ic_code(raw_code)
                rec = {
                    "file_pricelist": fpath.name,
                    "sheet_pricelist": actual_sheet,
                    "excel_row": r + 1,
                    "ic_code_raw": raw_code,
                    "ic_code_norm": norm_ic,
                    "desc_raw": raw_desc,
                    "desc_nospace": norm_no_space(raw_desc),
                    "desc_alnum": norm_alnum(raw_desc),
                }
                master_by_ic[norm_ic].append(rec)
                all_master_records.append(rec)
                count_loaded += 1

            print(
                f"--> [MASTER] Loaded {count_loaded:>4} item | {fpath.name} -> "
                f"'{actual_sheet}' (Header baris {header_row + 1}, "
                f"Kode={get_column_letter(code_idx + 1)}, Desc={get_column_letter(desc_idx + 1)})"
            )

    return master_by_ic, all_master_records, warnings_log


def load_order_data(base_dir: Path, config: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], List[str]]:
    warnings_log: List[str] = []
    order_path = base_dir / config["file_order"]
    if not order_path.exists():
        raise FileNotFoundError(f"File order tidak ditemukan: {order_path}")

    available_sheets, engine = list_excel_sheets(order_path)
    order_records: List[Dict[str, Any]] = []

    for ospec in config["order_sheets"]:
        target_sheet = ospec["sheet_name"]
        actual_sheet = resolve_sheet_name(target_sheet, available_sheets)
        if not actual_sheet:
            warnings_log.append(f"Sheet order '{target_sheet}' tidak ditemukan di '{order_path.name}'.")
            continue

        df = read_excel_raw(order_path, actual_sheet, preferred_engine=engine)
        header_row, code_idx, desc_idx, val_idx = detect_header_and_columns(
            df, ospec["code_spec"], ospec["desc_spec"], ospec["value_spec"]
        )
        code_label = ospec["code_spec"][0]
        n_cols = df.shape[1]

        count_rows = 0
        for r in range(header_row + 1, len(df)):
            raw_code = clean_text(df.iat[r, code_idx]) if code_idx < n_cols else ""
            raw_desc = clean_text(df.iat[r, desc_idx]) if desc_idx < n_cols else ""
            raw_val = df.iat[r, val_idx] if (val_idx is not None and val_idx < n_cols) else 0
            val_num = parse_numeric_value(raw_val)

            if raw_code and is_ignorable_code(raw_code, code_label):
                continue

            if not raw_code:
                if val_num > 0:
                    pass
                else:
                    continue

            order_records.append(
                {
                    "row_uid": len(order_records),
                    "sheet_order": actual_sheet,
                    "excel_row": r + 1,
                    "ic_code_raw": raw_code,
                    "ic_code_norm": normalize_ic_code(raw_code),
                    "desc_raw": raw_desc,
                    "desc_nospace": norm_no_space(raw_desc),
                    "desc_alnum": norm_alnum(raw_desc),
                    "value": val_num,
                    "order_flag": "ADA ORDER (VALUE > 0)" if val_num > 0 else "VALUE NOL (0)",
                }
            )
            count_rows += 1

        print(
            f"--> [ORDER ] Loaded {count_rows:>4} item | {order_path.name} -> "
            f"'{actual_sheet}' (Header baris {header_row + 1}, "
            f"Kode={get_column_letter(code_idx + 1)}, Desc={get_column_letter(desc_idx + 1)}, "
            f"Val={get_column_letter(val_idx + 1) if val_idx is not None else '-'})"
        )

    return order_records, warnings_log


def summarize_alnum_diff(order_alnum: str, price_alnum: str) -> str:
    sm = difflib.SequenceMatcher(None, order_alnum, price_alnum)
    diffs = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        o_seg = order_alnum[i1:i2]
        p_seg = price_alnum[j1:j2]
        if tag == "insert":
            diffs.append(f"Pricelist memuat tambahan '{p_seg}'")
        elif tag == "delete":
            diffs.append(f"Order memuat tambahan '{o_seg}'")
        elif tag == "replace":
            diffs.append(f"Order '{o_seg}' vs Pricelist '{p_seg}'")
    return "; ".join(diffs[:3])


def compare_descriptions(order_desc: str, price_desc: str) -> Tuple[int, str, float, str]:
    o_raw = order_desc.strip()
    p_raw = price_desc.strip()

    if not o_raw:
        return (
            6,
            "BERBEDA - DESKRIPSI ORDER KOSONG",
            0.0,
            "IC Code ditemukan di Pricelist, namun kolom Deskripsi pada file Order kosong.",
        )

    if o_raw == p_raw:
        return (1, "VALID - EXACT MATCH", 100.0, "Sesuai persis dengan Master Pricelist.")

    o_nospace = norm_no_space(o_raw)
    p_nospace = norm_no_space(p_raw)

    if o_nospace == p_nospace:
        if o_raw.upper() == p_raw.upper():
            detail = "hanya berbeda huruf besar/kecil (kapitalisasi)"
        elif re.sub(r"\s+", "", o_raw) == re.sub(r"\s+", "", p_raw):
            detail = "hanya berbeda penulisan spasi"
        else:
            detail = "hanya berbeda penulisan spasi dan huruf besar/kecil"
        return (
            2,
            "BERBEDA - BEDA SPASI / HURUF",
            99.0,
            f"Berbeda secara teks, namun barang SAMA ({detail}).",
        )

    o_alnum = norm_alnum(o_raw)
    p_alnum = norm_alnum(p_raw)

    if o_alnum and o_alnum == p_alnum:
        return (
            3,
            "BERBEDA - BEDA SPASI & TANDA BACA",
            97.5,
            "Berbeda secara teks, namun barang SAMA (hanya berbeda spasi dan/atau tanda baca seperti '-', '/', '.').",
        )

    sim_ratio = difflib.SequenceMatcher(None, o_alnum, p_alnum).ratio() * 100.0

    o_tokens = set(norm_tokens(o_raw))
    p_tokens = set(norm_tokens(p_raw))

    if len(o_alnum) >= 4 and (o_alnum in p_alnum or (o_tokens and o_tokens.issubset(p_tokens))):
        return (
            4,
            "BERBEDA - DESKRIPSI KURANG LENGKAP",
            round(sim_ratio, 1),
            f"Berbeda secara teks, namun barang SAMA (IC Code cocok). Deskripsi di Order lebih singkat/kurang lengkap dibanding Pricelist (Order hanya menulis '{o_raw}').",
        )

    if len(p_alnum) >= 4 and (p_alnum in o_alnum or (p_tokens and p_tokens.issubset(o_tokens))):
        return (
            4,
            "BERBEDA - DESKRIPSI KURANG LENGKAP",
            round(sim_ratio, 1),
            f"Berbeda secara teks, namun barang SAMA (IC Code cocok). Deskripsi di Pricelist lebih singkat dibanding Order (Pricelist hanya menulis '{p_raw}').",
        )

    if sim_ratio >= 85.0:
        diff_note = summarize_alnum_diff(o_alnum, p_alnum)
        extra = f" Selisih karakter: {diff_note}." if diff_note else ""
        return (
            5,
            "BERBEDA - KEMIRIPAN TINGGI (BEDA MINOR)",
            round(sim_ratio, 1),
            f"Berbeda secara teks, namun kemungkinan besar barang SAMA (kemiripan {sim_ratio:.1f}%). Terdapat perbedaan spasi/tanda baca atau kode kemasan.{extra}",
        )

    return (
        6,
        "BERBEDA - DESKRIPSI TIDAK SESUAI",
        round(sim_ratio, 1),
        f"PERHATIAN: IC Code cocok, tetapi deskripsi sangat berbeda (kemiripan {sim_ratio:.1f}%). Periksa kemungkinan salah IC Code atau salah deskripsi.",
    )


def reverse_lookup_by_desc(
    order_desc_alnum: str, all_master_records: List[Dict[str, Any]]
) -> Optional[Tuple[Dict[str, Any], float]]:
    if len(order_desc_alnum) < 4:
        return None

    best_rec = None
    best_score = 0.0

    for rec in all_master_records:
        p_alnum = rec["desc_alnum"]
        if not p_alnum:
            continue
        if order_desc_alnum == p_alnum:
            return rec, 100.0
        len_ratio = min(len(order_desc_alnum), len(p_alnum)) / max(len(order_desc_alnum), len(p_alnum))
        if len_ratio < 0.65:
            continue
        score = difflib.SequenceMatcher(None, order_desc_alnum, p_alnum).ratio() * 100.0
        if score > best_score:
            best_score = score
            best_rec = rec

    if best_rec and best_score >= 85.0:
        return best_rec, round(best_score, 1)
    return None


def run_lookup_audit(
    order_records: List[Dict[str, Any]],
    master_by_ic: Dict[str, List[Dict[str, Any]]],
    all_master_records: List[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    results = []

    for rec in order_records:
        ic_norm = rec["ic_code_norm"]
        row_out = dict(rec)

        if not ic_norm:
            row_out.update(
                {
                    "status_lookup": "ERROR - IC CODE KOSONG (ADA ORDER)",
                    "similarity_pct": 0.0,
                    "keterangan_audit": "Baris memiliki nilai Value > 0 tetapi IC Code kosong. Wajib dilengkapi.",
                    "ref_ic_code": "",
                    "ref_desc": "",
                    "ref_file": "",
                    "ref_sheet": "",
                    "ref_row": "",
                }
            )
            results.append(row_out)
            continue

        candidates = master_by_ic.get(ic_norm, [])

        if not candidates:
            suggestion = reverse_lookup_by_desc(rec["desc_alnum"], all_master_records)
            if suggestion:
                s_rec, s_score = suggestion
                note = (
                    f"IC Code '{rec['ic_code_raw']}' tidak ada di seluruh Master Pricelist. "
                    f"Saran: Deskripsi mirip ({s_score:.1f}%) dengan IC Code '{s_rec['ic_code_raw']}' "
                    f"di sheet '{s_rec['sheet_pricelist']}' ({s_rec['file_pricelist']}, Baris {s_rec['excel_row']})."
                )
            else:
                note = f"IC Code '{rec['ic_code_raw']}' tidak ditemukan di seluruh sheet Master Pricelist."

            row_out.update(
                {
                    "status_lookup": "ERROR - IC CODE TIDAK DITEMUKAN",
                    "similarity_pct": 0.0,
                    "keterangan_audit": note,
                    "ref_ic_code": "",
                    "ref_desc": "",
                    "ref_file": "",
                    "ref_sheet": "",
                    "ref_row": "",
                }
            )
            results.append(row_out)
            continue

        best_eval = None
        best_ref = None
        for cand in candidates:
            tier, status, sim_pct, note = compare_descriptions(rec["desc_raw"], cand["desc_raw"])
            eval_key = (tier, -sim_pct)
            if best_eval is None or eval_key < best_eval[0]:
                best_eval = (eval_key, status, sim_pct, note)
                best_ref = cand

        _, status, sim_pct, note = best_eval
        if len(candidates) > 1:
            other_sheets = sorted({c["sheet_pricelist"] for c in candidates})
            note += f" [Info: IC Code ini terdaftar di {len(candidates)} baris Master: {', '.join(other_sheets)}]."

        row_out.update(
            {
                "status_lookup": status,
                "similarity_pct": sim_pct,
                "keterangan_audit": note,
                "ref_ic_code": best_ref["ic_code_raw"],
                "ref_desc": best_ref["desc_raw"],
                "ref_file": best_ref["file_pricelist"],
                "ref_sheet": best_ref["sheet_pricelist"],
                "ref_row": best_ref["excel_row"],
            }
        )
        results.append(row_out)

    return results


def analyze_order_duplicates(results: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    by_ic: Dict[str, List[int]] = defaultdict(list)
    by_desc: Dict[str, List[int]] = defaultdict(list)

    for idx, r in enumerate(results):
        if r["ic_code_norm"]:
            by_ic[r["ic_code_norm"]].append(idx)
        if len(r["desc_alnum"]) >= 5:
            by_desc[r["desc_alnum"]].append(idx)

    for idx, r in enumerate(results):
        ic_peers = [j for j in by_ic.get(r["ic_code_norm"], []) if j != idx] if r["ic_code_norm"] else []
        desc_only_peers = [
            j
            for j in by_desc.get(r["desc_alnum"], [])
            if j != idx and results[j]["ic_code_norm"] != r["ic_code_norm"]
        ] if len(r["desc_alnum"]) >= 5 else []

        flags = []
        details = []

        if ic_peers:
            has_cross = any(results[j]["sheet_order"] != r["sheet_order"] for j in ic_peers)
            has_intra = any(results[j]["sheet_order"] == r["sheet_order"] for j in ic_peers)
            same_desc_any = any(results[j]["desc_alnum"] == r["desc_alnum"] for j in ic_peers)
            diff_desc_any = any(results[j]["desc_alnum"] != r["desc_alnum"] for j in ic_peers)

            scope = (
                "INTRA & CROSS-SHEET"
                if (has_cross and has_intra)
                else ("CROSS-SHEET" if has_cross else "INTRA-SHEET")
            )
            desc_state = (
                "IC & DESC SAMA"
                if (same_desc_any and not diff_desc_any)
                else ("IC SAMA, DESC BEDA" if (diff_desc_any and not same_desc_any) else "IC SAMA, DESC CAMPURAN")
            )
            flags.append(f"DUPLIKAT {scope} ({desc_state})")

            for j in ic_peers:
                p = results[j]
                rel = "Deskripsi SAMA" if p["desc_alnum"] == r["desc_alnum"] else "Deskripsi BEDA"
                details.append(
                    f"Sheet '{p['sheet_order']}' Baris {p['excel_row']} "
                    f"(IC: {p['ic_code_raw']}, Value: {p['value']:,.0f} | {rel})"
                )

        if desc_only_peers:
            flags.append("DUPLIKAT DESKRIPSI (IC BEDA)")
            for j in desc_only_peers:
                p = results[j]
                details.append(
                    f"Sheet '{p['sheet_order']}' Baris {p['excel_row']} "
                    f"(IC Beda: {p['ic_code_raw']}, Value: {p['value']:,.0f} | Deskripsi Sama)"
                )

        r["status_duplikat"] = " + ".join(flags) if flags else "UNIK"
        r["detail_duplikat"] = "; ".join(details) if details else "-"

    dup_report_rows: List[Dict[str, Any]] = []
    group_counter = 1

    for ic_norm, idxs in sorted(by_ic.items()):
        if len(idxs) < 2:
            continue
        items = [results[i] for i in idxs]
        sheets_involved = sorted({it["sheet_order"] for it in items})
        scope = "CROSS-SHEET" if len(sheets_involved) > 1 else "INTRA-SHEET"
        unique_descs = {it["desc_alnum"] for it in items}
        desc_note = "IC & Deskripsi Sama" if len(unique_descs) == 1 else "IC Sama, Deskripsi Berbeda"
        ordered_count = sum(1 for it in items if it["value"] > 0)

        if ordered_count >= 2:
            risk = "RISIKO TINGGI - DOUBLE ORDER (>1 BARIS ADA VALUE)"
        elif ordered_count == 1:
            risk = "SEDANG - HANYA 1 BARIS ADA VALUE"
        else:
            risk = "RENDAH - DUPLIKAT TEMPLATE (SEMUA VALUE 0)"

        gid = f"DUP-IC-{group_counter:03d}"
        group_counter += 1
        for it in items:
            dup_report_rows.append(
                {
                    "group_id": gid,
                    "jenis_duplikat": f"DUPLIKAT IC CODE ({scope})",
                    "kesamaan_desc": desc_note,
                    "tingkat_risiko": risk,
                    "jumlah_kemunculan": len(items),
                    "sheet_order": it["sheet_order"],
                    "excel_row": it["excel_row"],
                    "ic_code": it["ic_code_raw"],
                    "desc_order": it["desc_raw"],
                    "value": it["value"],
                    "status_lookup": it["status_lookup"],
                }
            )

    desc_group_counter = 1
    for desc_alnum, idxs in sorted(by_desc.items()):
        if len(idxs) < 2:
            continue
        items = [results[i] for i in idxs]
        unique_ics = {it["ic_code_norm"] for it in items if it["ic_code_norm"]}
        if len(unique_ics) < 2:
            continue

        sheets_involved = sorted({it["sheet_order"] for it in items})
        scope = "CROSS-SHEET" if len(sheets_involved) > 1 else "INTRA-SHEET"
        ordered_count = sum(1 for it in items if it["value"] > 0)
        risk = (
            "RISIKO TINGGI - DOUBLE ORDER (>1 BARIS ADA VALUE)"
            if ordered_count >= 2
            else ("SEDANG - HANYA 1 BARIS ADA VALUE" if ordered_count == 1 else "RENDAH - SEMUA VALUE 0")
        )

        gid = f"DUP-DESC-{desc_group_counter:03d}"
        desc_group_counter += 1
        for it in items:
            dup_report_rows.append(
                {
                    "group_id": gid,
                    "jenis_duplikat": f"DUPLIKAT DESKRIPSI - IC BEDA ({scope})",
                    "kesamaan_desc": "Deskripsi Sama, IC Code Berbeda",
                    "tingkat_risiko": risk,
                    "jumlah_kemunculan": len(items),
                    "sheet_order": it["sheet_order"],
                    "excel_row": it["excel_row"],
                    "ic_code": it["ic_code_raw"],
                    "desc_order": it["desc_raw"],
                    "value": it["value"],
                    "status_lookup": it["status_lookup"],
                }
            )

    return dup_report_rows


def analyze_master_anomalies(master_by_ic: Dict[str, List[Dict[str, Any]]]) -> List[Dict[str, Any]]:
    anomalies = []
    for ic_norm, recs in sorted(master_by_ic.items()):
        if len(recs) < 2:
            continue
        unique_descs = {r["desc_alnum"] for r in recs}
        status = "DUPLIKAT MASTER - DESKRIPSI SAMA" if len(unique_descs) == 1 else "KONFLIK MASTER - DESKRIPSI BEDA"
        for r in recs:
            anomalies.append(
                {
                    "ic_code": r["ic_code_raw"],
                    "status_master": status,
                    "jumlah_muncul": len(recs),
                    "file_pricelist": r["file_pricelist"],
                    "sheet_pricelist": r["sheet_pricelist"],
                    "excel_row": r["excel_row"],
                    "desc_pricelist": r["desc_raw"],
                }
            )
    return anomalies


THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

FILL_HEADER = PatternFill("solid", fgColor="1F3864")
FILL_SUBHEADER = PatternFill("solid", fgColor="2F5597")
FILL_ZEBRA = PatternFill("solid", fgColor="F7F9FC")
FILL_GREEN = PatternFill("solid", fgColor="E2EFDA")
FILL_YELLOW = PatternFill("solid", fgColor="FFF2CC")
FILL_ORANGE = PatternFill("solid", fgColor="FCE4D6")
FILL_RED = PatternFill("solid", fgColor="F8CBAD")
FILL_BLUE_SOFT = PatternFill("solid", fgColor="D9E1F2")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F3864")
FONT_SECTION = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_BODY = Font(name="Calibri", size=10, color="1F1F1F")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="1F1F1F")


def get_status_fill(status_text: str) -> Optional[PatternFill]:
    s = status_text.upper()
    if "EXACT MATCH" in s or s == "UNIK":
        return FILL_GREEN
    if any(k in s for k in ["BEDA SPASI", "KURANG LENGKAP", "KEMIRIPAN TINGGI", "SEDANG", "RENDAH"]):
        return FILL_YELLOW
    if any(k in s for k in ["TIDAK SESUAI", "ERROR", "RISIKO TINGGI", "KONFLIK", "DUPLIKAT"]):
        return FILL_RED
    return None


def style_data_sheet(
    ws,
    headers: List[str],
    rows: List[List[Any]],
    status_cols: Optional[List[int]] = None,
    currency_cols: Optional[List[int]] = None,
    pct_cols: Optional[List[int]] = None,
    wrap_cols: Optional[List[int]] = None,
    col_width_overrides: Optional[Dict[int, int]] = None,
) -> None:
    status_cols = set(status_cols or [])
    currency_cols = set(currency_cols or [])
    pct_cols = set(pct_cols or [])
    wrap_cols = set(wrap_cols or [])
    col_width_overrides = col_width_overrides or {}

    ws.append(headers)
    for col_i in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_i)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 28

    for r_idx, row_vals in enumerate(rows, start=2):
        ws.append(row_vals)
        is_even = r_idx % 2 == 0
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = FONT_BODY
            cell.border = THIN_BORDER

            if c_idx in currency_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="top")
            elif c_idx in pct_cols:
                cell.number_format = '0.0"%"'
                cell.alignment = Alignment(horizontal="right", vertical="top")
            elif c_idx in wrap_cols:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top")

            if c_idx in status_cols:
                sfill = get_status_fill(str(val))
                if sfill:
                    cell.fill = sfill
                    cell.font = FONT_BOLD
            elif is_even:
                cell.fill = FILL_ZEBRA

    for c_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(c_idx)
        if c_idx in col_width_overrides:
            ws.column_dimensions[col_letter].width = col_width_overrides[c_idx]
            continue
        max_len = len(str(headers[c_idx - 1]))
        for r_idx in range(2, min(len(rows) + 2, 500)):
            val = ws.cell(row=r_idx, column=c_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = max(12, min(max_len + 4, 48))

    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"


def build_summary_sheet(
    ws,
    config: Dict[str, Any],
    results: List[Dict[str, Any]],
    dup_rows: List[Dict[str, Any]],
    master_anomalies: List[Dict[str, Any]],
    warnings_log: List[str],
) -> None:
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = "LAPORAN AUDIT LOOKUP DATA ORDER vs MASTER PRICELIST"
    ws["A1"].font = FONT_TITLE
    ws["A2"] = f"File Order: {config['file_order']}  |  Waktu Generate: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    total_rows = len(results)
    ordered_rows = [r for r in results if r["value"] > 0]
    total_val = sum(r["value"] for r in results)
    exact_cnt = sum(1 for r in results if r["status_lookup"] == "VALID - EXACT MATCH")
    minor_cnt = sum(
        1
        for r in results
        if r["status_lookup"]
        in {
            "BERBEDA - BEDA SPASI / HURUF",
            "BERBEDA - BEDA SPASI & TANDA BACA",
            "BERBEDA - DESKRIPSI KURANG LENGKAP",
            "BERBEDA - KEMIRIPAN TINGGI (BEDA MINOR)",
        }
    )
    critical_cnt = total_rows - exact_cnt - minor_cnt
    dup_item_cnt = sum(1 for r in results if r["status_duplikat"] != "UNIK")
    high_risk_dup_groups = len(
        {d["group_id"] for d in dup_rows if "RISIKO TINGGI" in d["tingkat_risiko"]}
    )

    row_cursor = 4
    ws.cell(row=row_cursor, column=1, value="1. RINGKASAN EKSEKUTIF").font = FONT_SECTION
    for c in range(1, 5):
        ws.cell(row=row_cursor, column=c).fill = FILL_SUBHEADER
    row_cursor += 1

    kpi_headers = ["Indikator Audit", "Jumlah Baris / Grup", "Keterangan"]
    for c, h in enumerate(kpi_headers, start=1):
        cell = ws.cell(row=row_cursor, column=c, value=h)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = THIN_BORDER
    row_cursor += 1

    kpi_data = [
        ("Total Baris Order Diperiksa", total_rows, "Seluruh baris produk dari seluruh sheet pada [SHEET_ORDER]"),
        ("Total Baris dengan Value > 0", len(ordered_rows), f"Total Nilai Order: {total_val:,.0f}"),
        ("Valid - Exact Match (100%)", exact_cnt, "IC Code & Deskripsi sama persis dengan Master Pricelist"),
        ("Berbeda Minor (Barang Sama)", minor_cnt, "Beda spasi, tanda baca, deskripsi kurang lengkap, atau kode kemasan"),
        ("Temuan Kritis (Mismatch / Error)", critical_cnt, "Deskripsi tidak sesuai, IC Code tidak ditemukan, atau IC Code kosong"),
        ("Baris Terindikasi Duplikat", dup_item_cnt, f"Terdapat {high_risk_dup_groups} grup duplikat BERISIKO DOUBLE ORDER (Value > 0)"),
        ("Anomali Master Pricelist", len(master_anomalies), "Baris IC Code yang muncul >1 kali di file Master Pricelist"),
    ]
    for label, val, desc in kpi_data:
        ws.cell(row=row_cursor, column=1, value=label).font = FONT_BOLD
        c_val = ws.cell(row=row_cursor, column=2, value=val)
        c_val.number_format = "#,##0"
        c_val.alignment = Alignment(horizontal="right")
        ws.cell(row=row_cursor, column=3, value=desc).font = FONT_BODY
        for c in range(1, 4):
            ws.cell(row=row_cursor, column=c).border = THIN_BORDER
        row_cursor += 1

    row_cursor += 1
    ws.cell(row=row_cursor, column=1, value="2. RINCIAN STATUS LOOKUP").font = FONT_SECTION
    for c in range(1, 6):
        ws.cell(row=row_cursor, column=c).fill = FILL_SUBHEADER
    row_cursor += 1

    st_headers = ["Status Lookup", "Total Baris", "Baris (Value > 0)", "Total Value", "Porsi (%)"]
    for c, h in enumerate(st_headers, start=1):
        cell = ws.cell(row=row_cursor, column=c, value=h)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = THIN_BORDER
    row_cursor += 1

    status_order = [
        "VALID - EXACT MATCH",
        "BERBEDA - BEDA SPASI / HURUF",
        "BERBEDA - BEDA SPASI & TANDA BACA",
        "BERBEDA - DESKRIPSI KURANG LENGKAP",
        "BERBEDA - KEMIRIPAN TINGGI (BEDA MINOR)",
        "BERBEDA - DESKRIPSI TIDAK SESUAI",
        "BERBEDA - DESKRIPSI ORDER KOSONG",
        "ERROR - IC CODE TIDAK DITEMUKAN",
        "ERROR - IC CODE KOSONG (ADA ORDER)",
    ]
    for st in status_order:
        subset = [r for r in results if r["status_lookup"] == st]
        if not subset:
            continue
        sub_ord = sum(1 for r in subset if r["value"] > 0)
        sub_val = sum(r["value"] for r in subset)
        pct = (len(subset) / total_rows * 100.0) if total_rows else 0.0

        c1 = ws.cell(row=row_cursor, column=1, value=st)
        c1.font = FONT_BOLD
        sfill = get_status_fill(st)
        if sfill:
            c1.fill = sfill
        c2 = ws.cell(row=row_cursor, column=2, value=len(subset))
        c2.number_format = "#,##0"
        c3 = ws.cell(row=row_cursor, column=3, value=sub_ord)
        c3.number_format = "#,##0"
        c4 = ws.cell(row=row_cursor, column=4, value=sub_val)
        c4.number_format = "#,##0"
        c5 = ws.cell(row=row_cursor, column=5, value=round(pct, 1))
        c5.number_format = '0.0"%"'
        for c in range(1, 6):
            ws.cell(row=row_cursor, column=c).border = THIN_BORDER
        row_cursor += 1

    row_cursor += 1
    ws.cell(row=row_cursor, column=1, value="3. RINGKASAN PER SHEET ORDER").font = FONT_SECTION
    for c in range(1, 7):
        ws.cell(row=row_cursor, column=c).fill = FILL_SUBHEADER
    row_cursor += 1

    sh_headers = [
        "Sheet Order",
        "Total Baris",
        "Baris (Value > 0)",
        "Valid Exact",
        "Beda Minor",
        "Kritis / Error",
    ]
    for c, h in enumerate(sh_headers, start=1):
        cell = ws.cell(row=row_cursor, column=c, value=h)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = THIN_BORDER
    row_cursor += 1

    seen_sheets = list(dict.fromkeys(r["sheet_order"] for r in results))
    for sh in seen_sheets:
        sub = [r for r in results if r["sheet_order"] == sh]
        s_ord = sum(1 for r in sub if r["value"] > 0)
        s_ex = sum(1 for r in sub if r["status_lookup"] == "VALID - EXACT MATCH")
        s_min = sum(
            1
            for r in sub
            if r["status_lookup"]
            in {
                "BERBEDA - BEDA SPASI / HURUF",
                "BERBEDA - BEDA SPASI & TANDA BACA",
                "BERBEDA - DESKRIPSI KURANG LENGKAP",
                "BERBEDA - KEMIRIPAN TINGGI (BEDA MINOR)",
            }
        )
        s_err = len(sub) - s_ex - s_min

        vals = [sh, len(sub), s_ord, s_ex, s_min, s_err]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(row=row_cursor, column=c, value=v)
            cell.border = THIN_BORDER
            if c == 1:
                cell.font = FONT_BOLD
            else:
                cell.number_format = "#,##0"
        row_cursor += 1

    if warnings_log:
        row_cursor += 1
        ws.cell(row=row_cursor, column=1, value="4. CATATAN PERINGATAN SISTEM").font = FONT_SECTION
        for c in range(1, 4):
            ws.cell(row=row_cursor, column=c).fill = FILL_RED
        row_cursor += 1
        for w in warnings_log:
            ws.cell(row=row_cursor, column=1, value=w).font = FONT_BODY
            row_cursor += 1

    widths = {1: 42, 2: 18, 3: 55, 4: 20, 5: 16, 6: 16}
    for col_i, w in widths.items():
        ws.column_dimensions[get_column_letter(col_i)].width = w


def export_audit_excel(
    output_path: Path,
    config: Dict[str, Any],
    results: List[Dict[str, Any]],
    dup_rows: List[Dict[str, Any]],
    master_anomalies: List[Dict[str, Any]],
    warnings_log: List[str],
) -> None:
    wb = Workbook()

    lookup_headers = [
        "Sheet Order",
        "Baris Excel",
        "IC Code (Order)",
        "Deskripsi (Order)",
        "Value (Order)",
        "Status Order",
        "Status Lookup",
        "Kemiripan (%)",
        "Keterangan Audit",
        "IC Code (Pricelist)",
        "Deskripsi (Pricelist)",
        "File Pricelist",
        "Sheet Pricelist",
        "Baris Pricelist",
        "Status Duplikat",
        "Detail Lokasi Duplikat",
    ]

    def to_lookup_row(r: Dict[str, Any]) -> List[Any]:
        return [
            r["sheet_order"],
            r["excel_row"],
            r["ic_code_raw"],
            r["desc_raw"],
            r["value"],
            r["order_flag"],
            r["status_lookup"],
            r["similarity_pct"],
            r["keterangan_audit"],
            r["ref_ic_code"],
            r["ref_desc"],
            r["ref_file"],
            r["ref_sheet"],
            r["ref_row"],
            r["status_duplikat"],
            r["detail_duplikat"],
        ]

    ws_order = wb.active
    ws_order.title = "Cek_Order_Ada_Isi"
    active_order_items = [r for r in results if r["value"] > 0]
    style_data_sheet(
        ws_order,
        lookup_headers,
        [to_lookup_row(r) for r in active_order_items],
        status_cols=[7, 15],
        currency_cols=[5],
        pct_cols=[8],
        wrap_cols=[4, 9, 11, 16],
        col_width_overrides={4: 40, 7: 36, 9: 52, 11: 40, 15: 34, 16: 48},
    )

    ws_sum = wb.create_sheet("Executive_Summary")
    build_summary_sheet(ws_sum, config, results, dup_rows, master_anomalies, warnings_log)

    ws_prio = wb.create_sheet("Temuan_Prioritas")
    prio_items = [
        r
        for r in results
        if r["status_lookup"] != "VALID - EXACT MATCH" or r["status_duplikat"] != "UNIK"
    ]
    prio_items.sort(key=lambda x: (0 if x["value"] > 0 else 1, x["status_lookup"], x["sheet_order"], x["excel_row"]))
    style_data_sheet(
        ws_prio,
        lookup_headers,
        [to_lookup_row(r) for r in prio_items],
        status_cols=[7, 15],
        currency_cols=[5],
        pct_cols=[8],
        wrap_cols=[4, 9, 11, 16],
        col_width_overrides={4: 40, 7: 36, 9: 52, 11: 40, 15: 34, 16: 48},
    )

    ws_all = wb.create_sheet("Hasil_Lookup_Detail")
    style_data_sheet(
        ws_all,
        lookup_headers,
        [to_lookup_row(r) for r in results],
        status_cols=[7, 15],
        currency_cols=[5],
        pct_cols=[8],
        wrap_cols=[4, 9, 11, 16],
        col_width_overrides={4: 40, 7: 36, 9: 52, 11: 40, 15: 34, 16: 48},
    )

    ws_dup = wb.create_sheet("Laporan_Duplikat_Order")
    dup_headers = [
        "Group ID",
        "Jenis Duplikat",
        "Kesamaan Deskripsi",
        "Tingkat Risiko",
        "Jumlah Muncul",
        "Sheet Order",
        "Baris Excel",
        "IC Code",
        "Product Description (Order)",
        "Value (Order)",
        "Status Lookup",
    ]
    dup_data = [
        [
            d["group_id"],
            d["jenis_duplikat"],
            d["kesamaan_desc"],
            d["tingkat_risiko"],
            d["jumlah_kemunculan"],
            d["sheet_order"],
            d["excel_row"],
            d["ic_code"],
            d["desc_order"],
            d["value"],
            d["status_lookup"],
        ]
        for d in dup_rows
    ]
    style_data_sheet(
        ws_dup,
        dup_headers,
        dup_data,
        status_cols=[4, 11],
        currency_cols=[10],
        wrap_cols=[9],
        col_width_overrides={2: 34, 3: 28, 4: 42, 9: 44, 11: 36},
    )

    if master_anomalies:
        ws_mas = wb.create_sheet("Anomali_Master_Pricelist")
        mas_headers = [
            "IC Code",
            "Status Master",
            "Jumlah Muncul",
            "File Pricelist",
            "Sheet Pricelist",
            "Baris Excel",
            "Product Description (Pricelist)",
        ]
        mas_data = [
            [
                m["ic_code"],
                m["status_master"],
                m["jumlah_muncul"],
                m["file_pricelist"],
                m["sheet_pricelist"],
                m["excel_row"],
                m["desc_pricelist"],
            ]
            for m in master_anomalies
        ]
        style_data_sheet(
            ws_mas,
            mas_headers,
            mas_data,
            status_cols=[2],
            wrap_cols=[7],
            col_width_overrides={2: 34, 4: 48, 7: 46},
        )

    wb.save(output_path)


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    config_path = base_dir / "config.conf"

    print("--> ====================================================================")
    print("--> AUDIT LOOKUP DATA ORDER vs PRICELIST")
    print("--> ====================================================================")

    config = load_config(config_path)

    master_by_ic, all_master_records, warn_master = load_master_pricelist(base_dir, config)
    order_records, warn_order = load_order_data(base_dir, config)
    warnings_log = warn_master + warn_order

    print("--> --------------------------------------------------------------------")
    print(f"--> Total IC Code unik di Master Pricelist : {len(master_by_ic):,}")
    print(f"--> Total baris Order siap diaudit         : {len(order_records):,}")

    results = run_lookup_audit(order_records, master_by_ic, all_master_records)
    dup_rows = analyze_order_duplicates(results)
    master_anomalies = analyze_master_anomalies(master_by_ic)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = base_dir / f"Hasil_Audit_Lookup_Order_{timestamp}.xlsx"

    export_audit_excel(output_file, config, results, dup_rows, master_anomalies, warnings_log)

    print("--> ====================================================================")
    print(f"--> [SELESAI] Laporan Excel berhasil dibuat: {output_file}")
    if warnings_log:
        print("--> [PERINGATAN]:")
        for w in warnings_log:
            print(f"-->   - {w}")
    print("--> ====================================================================")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"--> [ERROR FATAL] {exc}", file=sys.stderr)
        sys.exit(1)