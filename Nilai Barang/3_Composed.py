import re
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FOLDER_INPUT = Path(__file__).resolve().parent
FILE_OUTPUT = FOLDER_INPUT / "Combine_All.xlsx"
EKSTENSI_VALID = {".xlsx", ".xls", ".xlsm"}

NAMA_BULAN_ID = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr",
    5: "Mei", 6: "Jun", 7: "Jul", 8: "Agu",
    9: "Sep", 10: "Okt", 11: "Nov", 12: "Des",
}

DEPO_INFO = {
    "SMG": {
        "nama": "Semarang",
        "gudang": [
            "2FIX", "GENUK B", "GRSK GENUK", "GUDANG P",
            "GUDANG RUSAK", "GUDANG SO", "MATARAM", "TUGU",
        ],
    },
    "PA": {
        "nama": "Pati",
        "gudang": ["GRSK PATI", "GSO PATI", "PATI KUDUS"],
    },
    "PWT": {
        "nama": "Purwokerto",
        "gudang": ["GRSK PWT", "GSO PWT", "PURWOKERTO"],
    },
    "TGL": {
        "nama": "Tegal",
        "gudang": ["GRSK TGL", "TEGAL"],
    },
    "SL": {
        "nama": "Solo",
        "gudang": ["GRSK SOLO", "GRSK SOLO 2", "GSO SOLO", "SOLO BARU", "SOLO"],
    },
    "MGL": {
        "nama": "Magelang",
        "gudang": ["GRSK MGL", "MGL", "REPACK MGL"],
    },
    "YY": {
        "nama": "Yogyakarta",
        "gudang": ["GRSK YY", "JOGJA", "JOGJA NEW", "REPACK YY"],
    },
    "MKS": {
        "nama": "Makassar",
        "gudang": ["GRSK MKS", "MAKASAR"],
    },
    "KDI": {
        "nama": "Kendari",
        "gudang": ["GRSK KDR", "KENDARI"],
    },
    "PLU": {
        "nama": "Palu",
        "gudang": ["GRSK PALU", "PALU"],
    },
}

MAPPING_CABANG = {k: v["gudang"] for k, v in DEPO_INFO.items()}
REGEX_FILE_BULAN = re.compile(r"^(\d{4})[\s\-_]+(\d{1,2})$")
REGEX_RIBUAN_ID = re.compile(r"^-?\d{1,3}(\.\d{3})+$")

FONT_FAMILY = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1B365D")         
FILL_BULAN_A = PatternFill("solid", fgColor="2B547E")     
FILL_BULAN_B = PatternFill("solid", fgColor="1F6E6C")    
FILL_SUBHDR = PatternFill("solid", fgColor="E2E8F0")     
FILL_SUBHDR_NILAI = PatternFill("solid", fgColor="FEF3C7")  
FILL_SUBHDR_QTY = PatternFill("solid", fgColor="DBEAFE")  

FILL_HDR_2025 = PatternFill("solid", fgColor="0F766E")   
FILL_SUB_2025 = PatternFill("solid", fgColor="CCFBF1")  
FILL_HDR_2026 = PatternFill("solid", fgColor="B45309")  
FILL_SUB_2026 = PatternFill("solid", fgColor="FEF3C7")    

FILL_ZEBRA = PatternFill("solid", fgColor="F8FAFC")
FILL_PUTIH = PatternFill("solid", fgColor="FFFFFF")
FILL_NILAI_SOFT = PatternFill("solid", fgColor="FFFBEB")   
FILL_QTY_SOFT = PatternFill("solid", fgColor="EFF6FF")      
FILL_PEAK_NILAI = PatternFill("solid", fgColor="D1FAE5")   
FILL_PEAK_QTY = PatternFill("solid", fgColor="E0F2FE")    
FILL_TOTAL = PatternFill("solid", fgColor="CBD5E1")        
FILL_KPI_BG = PatternFill("solid", fgColor="F1F5F9")

FILL_RANK_1 = PatternFill("solid", fgColor="FEF08A")       
FILL_RANK_2 = PatternFill("solid", fgColor="E2E8F0")       
FILL_RANK_3 = PatternFill("solid", fgColor="FED7AA")       

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=9, italic=True, color="E2E8F0")
FONT_BANNER = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_SUBHDR = Font(name=FONT_FAMILY, size=9, bold=True, color="102A43")
FONT_DATA = Font(name=FONT_FAMILY, size=9, bold=False, color="1E293B")
FONT_DATA_BOLD = Font(name=FONT_FAMILY, size=9, bold=True, color="0F172A")
FONT_MUTED = Font(name=FONT_FAMILY, size=9, bold=False, color="94A3B8")
FONT_PEAK_NILAI = Font(name=FONT_FAMILY, size=9, bold=True, color="065F46")
FONT_PEAK_QTY = Font(name=FONT_FAMILY, size=9, bold=True, color="075985")
FONT_VAL_2025 = Font(name=FONT_FAMILY, size=9, bold=True, color="115E59")
FONT_VAL_2026 = Font(name=FONT_FAMILY, size=9, bold=True, color="92400E")
FONT_TOTAL = Font(name=FONT_FAMILY, size=9, bold=True, color="0F172A")
FONT_KPI_LBL = Font(name=FONT_FAMILY, size=8, bold=True, color="475569")
FONT_KPI_VAL = Font(name=FONT_FAMILY, size=11, bold=True, color="1B365D")

SIDE_THIN = Side(style="thin", color="CBD5E1")
SIDE_MED_NAVY = Side(style="medium", color="1B365D")
SIDE_DOUBLE = Side(style="double", color="1B365D")
SIDE_HDR_BTM = Side(style="medium", color="0F172A")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

FMT_ANGKA = "#,##0.00"
FMT_QTY = "#,##0.00"
FMT_INT = "#,##0"

def baca_semua_sheet_aman(file_path: Path) -> dict:
    ext = file_path.suffix.lower()
    engines = ["calamine", "xlrd", "openpyxl"] if ext == ".xls" else ["calamine", "openpyxl"]
    last_err = None
    for engine in engines:
        try:
            return pd.read_excel(file_path, sheet_name=None, header=0, dtype=object, engine=engine)
        except Exception as err:
            last_err = err
    raise RuntimeError(f"Gagal membaca {file_path.name}: {last_err}")


def bersihkan_teks(val) -> str:
    if val is None or pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).replace("\xa0", " ").strip().lstrip("'`").strip()


def parse_angka(val) -> float:
    if val is None or pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)

    s = str(val).replace("\xa0", "").strip().lstrip("'`").strip()
    if not s or s in {"-", "--", "nan", "None"}:
        return 0.0

    negatif = False
    if s.startswith("(") and s.endswith(")"):
        negatif = True
        s = s[1:-1].strip()

    s = re.sub(r"(?i)^rp\.?", "", s).replace(" ", "")
    if not s:
        return 0.0

    ada_titik = "." in s
    ada_koma = "," in s

    if ada_titik and ada_koma:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif ada_koma:
        s = s.replace(",", "") if s.count(",") > 1 else s.replace(",", ".")
    elif ada_titik and REGEX_RIBUAN_ID.match(s):
        s = s.replace(".", "")

    try:
        hasil = float(s)
        return -hasil if negatif else hasil
    except ValueError:
        return 0.0


def format_label_bulan(tahun: int, bulan: int) -> str:
    return f"{NAMA_BULAN_ID[bulan]} {str(tahun)[-2:]}"


def format_tampilan_angka(val: float, desimal: int = 2) -> str:
    return f"{val:,.{desimal}f}" if desimal > 0 else f"{val:,.0f}"


def buat_border(left=SIDE_THIN, right=SIDE_THIN, top=SIDE_THIN, bottom=SIDE_THIN) -> Border:
    return Border(left=left, right=right, top=top, bottom=bottom)


def terapkan_autofit(ws, lebar_kolom: dict, min_width: float = 9.0, max_width: float = 46.0) -> None:
    for col_idx, max_len in lebar_kolom.items():
        lebar = max(min_width, min(max_len + 3.2, max_width))
        ws.column_dimensions[get_column_letter(col_idx)].width = round(lebar, 1)


def catat_lebar(lebar_dict: dict, col_idx: int, teks: str, faktor: float = 1.05) -> None:
    panjang = len(str(teks)) * faktor
    if panjang > lebar_dict.get(col_idx, 0):
        lebar_dict[col_idx] = panjang


def kumpulkan_file_terurut(folder: Path) -> list:
    hasil = []
    for f in folder.iterdir():
        if not f.is_file() or f.suffix.lower() not in EKSTENSI_VALID:
            continue
        if f.name.startswith("~$") or f.resolve() == FILE_OUTPUT.resolve():
            continue

        cocok = REGEX_FILE_BULAN.match(f.stem.strip())
        if not cocok:
            continue

        tahun = int(cocok.group(1))
        bulan = int(cocok.group(2))
        if 1 <= bulan <= 12:
            hasil.append({
                "path": f,
                "tahun": tahun,
                "bulan": bulan,
                "key": f"{tahun:04d}-{bulan:02d}",
                "label": format_label_bulan(tahun, bulan),
            })

    hasil.sort(key=lambda x: (x["tahun"], x["bulan"]))
    return hasil

def muat_seluruh_data(daftar_file: list):
    master_items = {}
    data_cabang = {cab: {f["key"]: {} for f in daftar_file} for cab in MAPPING_CABANG}

    for idx, info_file in enumerate(daftar_file, start=1):
        path = info_file["path"]
        m_key = info_file["key"]
        print(f"  [{idx:02d}/{len(daftar_file):02d}] Membaca {path.name} -> {info_file['label']} ...")

        sheets_dict = baca_semua_sheet_aman(path)
        peta_sheet = {str(k).strip().upper(): v for k, v in sheets_dict.items()}

        for cabang, daftar_gudang in MAPPING_CABANG.items():
            if cabang.upper() not in peta_sheet:
                continue

            df = peta_sheet[cabang.upper()]
            peta_kol = {str(c).replace("\xa0", " ").strip().upper(): c for c in df.columns}

            col_no = peta_kol.get("NO. BARANG")
            col_desc = peta_kol.get("DESKRIPSI BARANG")
            col_biaya = peta_kol.get("BIAYA RATA-RATA")
            col_nilai = peta_kol.get("NILAI")
            col_qty = peta_kol.get("TOTAL QTY")

            if not col_no:
                continue

            for _, row in df.iterrows():
                no_brg = bersihkan_teks(row[col_no])
                desc_brg = bersihkan_teks(row[col_desc]) if col_desc else ""
                if not no_brg:
                    continue

                if no_brg not in master_items or len(desc_brg) > len(master_items[no_brg]):
                    master_items[no_brg] = desc_brg

                biaya = parse_angka(row[col_biaya]) if col_biaya else 0.0

                gudang_vals = {}
                total_qty_hitung = 0.0
                for g in daftar_gudang:
                    col_g = peta_kol.get(g.upper())
                    val_g = parse_angka(row[col_g]) if col_g else 0.0
                    gudang_vals[g] = val_g
                    total_qty_hitung += val_g

                qty_baca = parse_angka(row[col_qty]) if col_qty else 0.0
                total_qty = total_qty_hitung if total_qty_hitung != 0 else qty_baca

                nilai_hitung = biaya * total_qty
                nilai_baca = parse_angka(row[col_nilai]) if col_nilai else 0.0
                nilai = nilai_hitung if (nilai_hitung != 0 or total_qty == 0) else nilai_baca

                data_cabang[cabang][m_key][no_brg] = {
                    "biaya": biaya,
                    "nilai": nilai,
                    "qty": total_qty,
                    "gudang": gudang_vals,
                }

    urutan_barang = sorted(master_items.keys())
    return urutan_barang, master_items, data_cabang

def bangun_sheet_cabang(
    wb: Workbook,
    cabang: str,
    daftar_gudang: list,
    daftar_file: list,
    urutan_barang: list,
    master_items: dict,
    data_cabang: dict,
) -> tuple:
    ws = wb.create_sheet(title=cabang)
    ws.sheet_properties.tabColor = "1B365D"
    ws.views.sheetView[0].showGridLines = True

    lebar_kolom = {}
    peta_ref_bulan = {}

    ws.merge_cells("A1:A2")
    ws.merge_cells("B1:B2")

    for col_i, judul in [(1, "No. Barang"), (2, "Deskripsi Barang")]:
        c = ws.cell(row=1, column=col_i, value=judul)
        c.font = FONT_BANNER
        c.fill = FILL_NAVY
        c.alignment = ALIGN_CENTER
        c.border = buat_border(
            left=SIDE_MED_NAVY if col_i == 1 else SIDE_THIN,
            right=SIDE_MED_NAVY if col_i == 2 else SIDE_THIN,
            top=SIDE_MED_NAVY, bottom=SIDE_HDR_BTM,
        )
        ws.cell(row=2, column=col_i).border = buat_border(
            left=SIDE_MED_NAVY if col_i == 1 else SIDE_THIN,
            right=SIDE_MED_NAVY if col_i == 2 else SIDE_THIN,
            top=SIDE_THIN, bottom=SIDE_HDR_BTM,
        )
        catat_lebar(lebar_kolom, col_i, judul, 1.15)

    sub_kolom_template = ["Biaya Rata-rata", "NILAI", "TOTAL QTY", *daftar_gudang]
    lebar_blok = len(sub_kolom_template)

    col_cursor = 3
    for m_idx, info_file in enumerate(daftar_file):
        m_key = info_file["key"]
        m_label = info_file["label"]
        start_col = col_cursor
        end_col = col_cursor + lebar_blok - 1

        fill_banner = FILL_BULAN_A if m_idx % 2 == 0 else FILL_BULAN_B

        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        c_bulan = ws.cell(row=1, column=start_col, value=m_label)
        c_bulan.font = FONT_BANNER
        c_bulan.fill = fill_banner
        c_bulan.alignment = ALIGN_CENTER

        for c_i in range(start_col, end_col + 1):
            ws.cell(row=1, column=c_i).border = buat_border(
                left=SIDE_MED_NAVY if c_i == start_col else SIDE_THIN,
                right=SIDE_MED_NAVY if c_i == end_col else SIDE_THIN,
                top=SIDE_MED_NAVY, bottom=SIDE_THIN,
            )

        for offset, nama_sub in enumerate(sub_kolom_template):
            c_i = start_col + offset
            cell_sub = ws.cell(row=2, column=c_i, value=nama_sub)
            cell_sub.font = FONT_SUBHDR
            cell_sub.alignment = ALIGN_CENTER

            if nama_sub == "NILAI":
                cell_sub.fill = FILL_SUBHDR_NILAI
            elif nama_sub == "TOTAL QTY":
                cell_sub.fill = FILL_SUBHDR_QTY
            else:
                cell_sub.fill = FILL_SUBHDR

            cell_sub.border = buat_border(
                left=SIDE_MED_NAVY if c_i == start_col else SIDE_THIN,
                right=SIDE_MED_NAVY if c_i == end_col else SIDE_THIN,
                top=SIDE_THIN, bottom=SIDE_HDR_BTM,
            )
            catat_lebar(lebar_kolom, c_i, nama_sub, 1.1)

        peta_ref_bulan[m_key] = {
            "nilai": get_column_letter(start_col + 1),
            "qty": get_column_letter(start_col + 2),
        }
        col_cursor = end_col + 1

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 26

    baris_mulai = 3
    for idx_brg, no_brg in enumerate(urutan_barang):
        r = baris_mulai + idx_brg
        desc_brg = master_items[no_brg]
        fill_baris = FILL_ZEBRA if idx_brg % 2 == 1 else FILL_PUTIH

        c_no = ws.cell(row=r, column=1, value=no_brg)
        c_no.font = FONT_DATA_BOLD
        c_no.fill = fill_baris
        c_no.alignment = ALIGN_LEFT
        c_no.number_format = "@"
        c_no.border = buat_border(left=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 1, no_brg)

        c_desc = ws.cell(row=r, column=2, value=desc_brg)
        c_desc.font = FONT_DATA
        c_desc.fill = fill_baris
        c_desc.alignment = ALIGN_LEFT
        c_desc.border = buat_border(right=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 2, desc_brg)

        col_cursor = 3
        for info_file in daftar_file:
            m_key = info_file["key"]
            rec = data_cabang[cabang][m_key].get(no_brg)
            biaya = rec["biaya"] if rec else 0.0
            qty_calc = rec["qty"] if rec else 0.0
            nilai_calc = rec["nilai"] if rec else 0.0
            gudang_map = rec["gudang"] if rec else {}

            start_col = col_cursor
            end_col = col_cursor + lebar_blok - 1

            col_biaya_let = get_column_letter(start_col)
            col_qty_let = get_column_letter(start_col + 2)
            col_gd_awal = get_column_letter(start_col + 3)
            col_gd_akhir = get_column_letter(end_col)

            c_b = ws.cell(row=r, column=start_col, value=biaya)
            c_b.font = FONT_DATA if biaya != 0 else FONT_MUTED
            c_b.fill = fill_baris
            c_b.alignment = ALIGN_RIGHT
            c_b.number_format = FMT_ANGKA
            c_b.border = buat_border(left=SIDE_MED_NAVY)
            catat_lebar(lebar_kolom, start_col, format_tampilan_angka(biaya))

            c_n = ws.cell(row=r, column=start_col + 1, value=f"={col_biaya_let}{r}*{col_qty_let}{r}")
            c_n.font = FONT_DATA_BOLD if nilai_calc != 0 else FONT_MUTED
            c_n.fill = FILL_NILAI_SOFT if nilai_calc != 0 else fill_baris
            c_n.alignment = ALIGN_RIGHT
            c_n.number_format = FMT_ANGKA
            c_n.border = buat_border()
            catat_lebar(lebar_kolom, start_col + 1, format_tampilan_angka(nilai_calc))

            c_q = ws.cell(row=r, column=start_col + 2, value=f"=SUM({col_gd_awal}{r}:{col_gd_akhir}{r})")
            c_q.font = FONT_DATA_BOLD if qty_calc != 0 else FONT_MUTED
            c_q.fill = FILL_QTY_SOFT if qty_calc != 0 else fill_baris
            c_q.alignment = ALIGN_RIGHT
            c_q.number_format = FMT_QTY
            c_q.border = buat_border()
            catat_lebar(lebar_kolom, start_col + 2, format_tampilan_angka(qty_calc))

            for g_off, g_nama in enumerate(daftar_gudang):
                c_i = start_col + 3 + g_off
                g_val = gudang_map.get(g_nama, 0.0)
                c_g = ws.cell(row=r, column=c_i, value=g_val)
                c_g.font = FONT_DATA if g_val != 0 else FONT_MUTED
                c_g.fill = fill_baris
                c_g.alignment = ALIGN_RIGHT
                c_g.number_format = FMT_QTY
                c_g.border = buat_border(right=SIDE_MED_NAVY if c_i == end_col else SIDE_THIN)
                catat_lebar(lebar_kolom, c_i, format_tampilan_angka(g_val))

            col_cursor = end_col + 1

        ws.row_dimensions[r].height = 18

    baris_akhir_data = baris_mulai + len(urutan_barang) - 1
    r_tot = baris_akhir_data + 1
    ws.row_dimensions[r_tot].height = 22

    ws.merge_cells(start_row=r_tot, start_column=1, end_row=r_tot, end_column=2)
    c_tot_lbl = ws.cell(row=r_tot, column=1, value=f"GRAND TOTAL ({cabang})")
    c_tot_lbl.font = FONT_TOTAL
    c_tot_lbl.fill = FILL_TOTAL
    c_tot_lbl.alignment = ALIGN_CENTER
    c_tot_lbl.border = buat_border(left=SIDE_MED_NAVY, top=SIDE_HDR_BTM, bottom=SIDE_DOUBLE)
    ws.cell(row=r_tot, column=2).fill = FILL_TOTAL
    ws.cell(row=r_tot, column=2).border = buat_border(right=SIDE_MED_NAVY, top=SIDE_HDR_BTM, bottom=SIDE_DOUBLE)

    col_cursor = 3
    for info_file in daftar_file:
        m_key = info_file["key"]
        start_col = col_cursor
        end_col = col_cursor + lebar_blok - 1

        sum_nilai = sum(data_cabang[cabang][m_key].get(nb, {}).get("nilai", 0.0) for nb in urutan_barang)
        sum_qty = sum(data_cabang[cabang][m_key].get(nb, {}).get("qty", 0.0) for nb in urutan_barang)

        for offset in range(lebar_blok):
            c_i = start_col + offset
            col_let = get_column_letter(c_i)
            cell = ws.cell(row=r_tot, column=c_i)
            cell.font = FONT_TOTAL
            cell.fill = FILL_TOTAL
            cell.border = buat_border(
                left=SIDE_MED_NAVY if c_i == start_col else SIDE_THIN,
                right=SIDE_MED_NAVY if c_i == end_col else SIDE_THIN,
                top=SIDE_HDR_BTM, bottom=SIDE_DOUBLE,
            )

            if offset == 0:
                cell.value = "-"
                cell.alignment = ALIGN_CENTER
            else:
                cell.value = f"=SUM({col_let}{baris_mulai}:{col_let}{baris_akhir_data})"
                cell.alignment = ALIGN_RIGHT
                cell.number_format = FMT_ANGKA
                if offset == 1:
                    cell.fill = FILL_SUBHDR_NILAI
                    catat_lebar(lebar_kolom, c_i, format_tampilan_angka(sum_nilai), 1.1)
                elif offset == 2:
                    cell.fill = FILL_SUBHDR_QTY
                    catat_lebar(lebar_kolom, c_i, format_tampilan_angka(sum_qty), 1.1)

        col_cursor = end_col + 1

    ws.freeze_panes = "C3"
    ws.auto_filter.ref = f"A2:{get_column_letter(col_cursor - 1)}{baris_akhir_data}"
    terapkan_autofit(ws, lebar_kolom)

    return peta_ref_bulan, r_tot

def bangun_sheet_all_pisah_tahun(
    wb: Workbook,
    daftar_file: list,
    data_cabang: dict,
    urutan_barang: list,
    peta_ref_semua_cabang: dict,
    baris_grand_total_cabang: dict,
) -> None:
    ws = wb.create_sheet(title="All", index=0)
    ws.sheet_properties.tabColor = "D97706"
    ws.views.sheetView[0].showGridLines = True

    daftar_cabang = list(DEPO_INFO.keys())
    lebar_kolom = {}

    files_2025 = [f for f in daftar_file if f["tahun"] == 2025]
    files_2026 = [f for f in daftar_file if f["tahun"] == 2026]

    rekap_depo = []
    tot_per_bln = {f["key"]: {"nilai": 0.0, "qty": 0.0} for f in daftar_file}

    for cab in daftar_cabang:
        nama_wilayah = DEPO_INFO[cab]["nama"]
        bulanan = {}

        max_n_25 = -1.0
        bln_n_25 = "-"
        key_n_25 = None
        qty_peak_25 = 0.0

        max_n_26 = -1.0
        bln_n_26 = "-"
        key_n_26 = None
        qty_peak_26 = 0.0

        for info_file in daftar_file:
            m_key = info_file["key"]
            m_lbl = info_file["label"]
            thn = info_file["tahun"]

            tot_n_bln = sum(data_cabang[cab][m_key].get(nb, {}).get("nilai", 0.0) for nb in urutan_barang)
            tot_q_bln = sum(data_cabang[cab][m_key].get(nb, {}).get("qty", 0.0) for nb in urutan_barang)

            bulanan[m_key] = {"nilai": tot_n_bln, "qty": tot_q_bln}
            tot_per_bln[m_key]["nilai"] += tot_n_bln
            tot_per_bln[m_key]["qty"] += tot_q_bln

            if thn == 2025:
                if tot_n_bln > max_n_25:
                    max_n_25 = tot_n_bln
                    bln_n_25 = m_lbl if tot_n_bln > 0 else "-"
                    key_n_25 = m_key if tot_n_bln > 0 else None
                    qty_peak_25 = tot_q_bln if tot_n_bln > 0 else 0.0
            elif thn == 2026:
                if tot_n_bln > max_n_26:
                    max_n_26 = tot_n_bln
                    bln_n_26 = m_lbl if tot_n_bln > 0 else "-"
                    key_n_26 = m_key if tot_n_bln > 0 else None
                    qty_peak_26 = tot_q_bln if tot_n_bln > 0 else 0.0

        rekap_depo.append({
            "kode": cab,
            "nama": nama_wilayah,
            "max_n_25": max(0.0, max_n_25),
            "bln_n_25": bln_n_25,
            "key_n_25": key_n_25,
            "qty_peak_25": qty_peak_25,
            "max_n_26": max(0.0, max_n_26),
            "bln_n_26": bln_n_26,
            "key_n_26": key_n_26,
            "qty_peak_26": qty_peak_26,
            "bulanan": bulanan,
        })

    rekap_depo.sort(key=lambda x: (-x["max_n_26"], -x["max_n_25"], x["kode"]))

    bln_peak_25_key = max(files_2025, key=lambda f: tot_per_bln[f["key"]]["nilai"])["key"] if files_2025 else None
    bln_peak_25_lbl = next((f["label"] for f in files_2025 if f["key"] == bln_peak_25_key), "-")
    bln_peak_25_val = tot_per_bln[bln_peak_25_key]["nilai"] if bln_peak_25_key else 0.0

    bln_peak_26_key = max(files_2026, key=lambda f: tot_per_bln[f["key"]]["nilai"])["key"] if files_2026 else None
    bln_peak_26_lbl = next((f["label"] for f in files_2026 if f["key"] == bln_peak_26_key), "-")
    bln_peak_26_val = tot_per_bln[bln_peak_26_key]["nilai"] if bln_peak_26_key else 0.0

    periode_str = f"{daftar_file[0]['label']} s/d {daftar_file[-1]['label']}"
    top_depo_26 = rekap_depo[0] if rekap_depo else None

    total_kolom = 11 + (len(daftar_file) * 2)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(total_kolom, 16))
    c_title = ws.cell(
        row=1, column=1,
        value="DASHBOARD PERBANDINGAN NILAI TERTINGGI PER DEPO (2025 vs 2026)",
    )
    c_title.font = FONT_TITLE
    c_title.fill = FILL_NAVY
    c_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=min(total_kolom, 16))
    c_sub = ws.cell(
        row=2, column=1,
        value=(
            "Komparasi 10 Depo | Rekor Tertinggi: Tahun 2025 (Teal) & Tahun 2026 (Amber) | "
            "QTY Merujuk ke Bulan Puncak Nilai yang Sama | Diurutkan dari Nilai 2026 Terbesar"
        ),
    )
    c_sub.font = FONT_SUBTITLE
    c_sub.fill = FILL_NAVY
    c_sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19

    ws.row_dimensions[3].height = 8
    ws.row_dimensions[4].height = 16
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 8

    kpi_cards = [
        (1, 2, "TOTAL DEPO", f"{len(daftar_cabang)} Depo Aktif"),
        (3, 4, "PERIODE PEMBANDING", f"{len(daftar_file)} Bulan ({periode_str})"),
        (5, 7, "PUNCAK NASIONAL 2025", f"{bln_peak_25_lbl} (Rp {format_tampilan_angka(bln_peak_25_val)})"),
        (8, 10, "PUNCAK NASIONAL 2026", f"{bln_peak_26_lbl} (Rp {format_tampilan_angka(bln_peak_26_val)})"),
        (11, min(total_kolom, 14), "DEPO #1 DI TAHUN 2026",
         f"{top_depo_26['kode']} ({top_depo_26['nama']}) - Rp {format_tampilan_angka(top_depo_26['max_n_26'])}" if top_depo_26 else "-"),
    ]
    for c_start, c_end, lbl, val in kpi_cards:
        ws.merge_cells(start_row=4, start_column=c_start, end_row=4, end_column=c_end)
        ws.merge_cells(start_row=5, start_column=c_start, end_row=5, end_column=c_end)

        cl = ws.cell(row=4, column=c_start, value=lbl)
        cl.font = FONT_KPI_LBL
        cl.fill = FILL_KPI_BG
        cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        cv = ws.cell(row=5, column=c_start, value=val)
        cv.font = FONT_KPI_VAL
        cv.fill = FILL_KPI_BG
        cv.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for cc in range(c_start, c_end + 1):
            ws.cell(row=4, column=cc).border = buat_border(
                left=SIDE_MED_NAVY if cc == c_start else SIDE_THIN,
                right=SIDE_MED_NAVY if cc == c_end else SIDE_THIN,
                top=SIDE_MED_NAVY, bottom=None,
            )
            ws.cell(row=5, column=cc).border = buat_border(
                left=SIDE_MED_NAVY if cc == c_start else SIDE_THIN,
                right=SIDE_MED_NAVY if cc == c_end else SIDE_THIN,
                top=None, bottom=SIDE_MED_NAVY,
            )

    row_banner = 7
    row_subhdr = 8
    ws.row_dimensions[row_banner].height = 24
    ws.row_dimensions[row_subhdr].height = 28

    ws.merge_cells(start_row=row_banner, start_column=1, end_row=row_banner, end_column=3)
    c_id = ws.cell(row=row_banner, column=1, value="IDENTITAS DEPO")
    c_id.font = FONT_BANNER
    c_id.fill = FILL_NAVY
    c_id.alignment = ALIGN_CENTER
    for cc in range(1, 4):
        ws.cell(row=row_banner, column=cc).border = buat_border(
            left=SIDE_MED_NAVY if cc == 1 else SIDE_THIN,
            right=SIDE_MED_NAVY if cc == 3 else SIDE_THIN,
            top=SIDE_MED_NAVY, bottom=SIDE_THIN,
        )

    for cc, judul in [(1, "Rank"), (2, "Kode Depo"), (3, "Nama Area / Wilayah")]:
        cs = ws.cell(row=row_subhdr, column=cc, value=judul)
        cs.font = FONT_SUBHDR
        cs.fill = FILL_SUBHDR
        cs.alignment = ALIGN_CENTER
        cs.border = buat_border(
            left=SIDE_MED_NAVY if cc == 1 else SIDE_THIN,
            right=SIDE_MED_NAVY if cc == 3 else SIDE_THIN,
            top=SIDE_THIN, bottom=SIDE_HDR_BTM,
        )
        catat_lebar(lebar_kolom, cc, judul, 1.15)

    ws.merge_cells(start_row=row_banner, start_column=4, end_row=row_banner, end_column=7)
    c_p25 = ws.cell(row=row_banner, column=4, value="REKOR TERTINGGI 2025")
    c_p25.font = FONT_BANNER
    c_p25.fill = FILL_HDR_2025
    c_p25.alignment = ALIGN_CENTER
    for cc in range(4, 8):
        ws.cell(row=row_banner, column=cc).border = buat_border(
            left=SIDE_MED_NAVY if cc == 4 else SIDE_THIN,
            right=SIDE_MED_NAVY if cc == 7 else SIDE_THIN,
            top=SIDE_MED_NAVY, bottom=SIDE_THIN,
        )

    sub_2025 = [
        (4, "NILAI TERTINGGI 2025"),
        (5, "Bulan Puncak (Nilai)"),
        (6, "QTY TERTINGGI 2025"),
        (7, "Bulan Puncak (Qty)"),
    ]
    for cc, judul in sub_2025:
        cs = ws.cell(row=row_subhdr, column=cc, value=judul)
        cs.font = FONT_SUBHDR
        cs.fill = FILL_SUB_2025
        cs.alignment = ALIGN_CENTER
        cs.border = buat_border(
            left=SIDE_MED_NAVY if cc == 4 else SIDE_THIN,
            right=SIDE_MED_NAVY if cc == 7 else SIDE_THIN,
            top=SIDE_THIN, bottom=SIDE_HDR_BTM,
        )
        catat_lebar(lebar_kolom, cc, judul, 1.1)

    ws.merge_cells(start_row=row_banner, start_column=8, end_row=row_banner, end_column=11)
    c_p26 = ws.cell(row=row_banner, column=8, value="REKOR TERTINGGI 2026")
    c_p26.font = FONT_BANNER
    c_p26.fill = FILL_HDR_2026
    c_p26.alignment = ALIGN_CENTER
    for cc in range(8, 12):
        ws.cell(row=row_banner, column=cc).border = buat_border(
            left=SIDE_MED_NAVY if cc == 8 else SIDE_THIN,
            right=SIDE_MED_NAVY if cc == 11 else SIDE_THIN,
            top=SIDE_MED_NAVY, bottom=SIDE_THIN,
        )

    sub_2026 = [
        (8, "NILAI TERTINGGI 2026"),
        (9, "Bulan Puncak (Nilai)"),
        (10, "QTY TERTINGGI 2026"),
        (11, "Bulan Puncak (Qty)"),
    ]
    for cc, judul in sub_2026:
        cs = ws.cell(row=row_subhdr, column=cc, value=judul)
        cs.font = FONT_SUBHDR
        cs.fill = FILL_SUB_2026
        cs.alignment = ALIGN_CENTER
        cs.border = buat_border(
            left=SIDE_MED_NAVY if cc == 8 else SIDE_THIN,
            right=SIDE_MED_NAVY if cc == 11 else SIDE_THIN,
            top=SIDE_THIN, bottom=SIDE_HDR_BTM,
        )
        catat_lebar(lebar_kolom, cc, judul, 1.1)

    peta_kolom_bulanan = {}
    col_cursor = 12

    for m_idx, info_file in enumerate(daftar_file):
        m_label = info_file["label"]
        m_key = info_file["key"]
        c_n_idx = col_cursor
        c_q_idx = col_cursor + 1

        peta_kolom_bulanan[m_key] = {
            "nilai": get_column_letter(c_n_idx),
            "qty": get_column_letter(c_q_idx),
            "thn": info_file["tahun"],
        }

        fill_b = FILL_BULAN_A if m_idx % 2 == 0 else FILL_BULAN_B
        ws.merge_cells(start_row=row_banner, start_column=c_n_idx, end_row=row_banner, end_column=c_q_idx)
        cb = ws.cell(row=row_banner, column=c_n_idx, value=m_label)
        cb.font = FONT_BANNER
        cb.fill = fill_b
        cb.alignment = ALIGN_CENTER
        ws.cell(row=row_banner, column=c_n_idx).border = buat_border(left=SIDE_MED_NAVY, top=SIDE_MED_NAVY)
        ws.cell(row=row_banner, column=c_q_idx).border = buat_border(right=SIDE_MED_NAVY, top=SIDE_MED_NAVY)

        cn_sub = ws.cell(row=row_subhdr, column=c_n_idx, value="NILAI")
        cn_sub.font = FONT_SUBHDR
        cn_sub.fill = FILL_SUBHDR_NILAI
        cn_sub.alignment = ALIGN_CENTER
        cn_sub.border = buat_border(left=SIDE_MED_NAVY, bottom=SIDE_HDR_BTM)
        catat_lebar(lebar_kolom, c_n_idx, "NILAI", 1.2)

        cq_sub = ws.cell(row=row_subhdr, column=c_q_idx, value="TOTAL QTY")
        cq_sub.font = FONT_SUBHDR
        cq_sub.fill = FILL_SUBHDR_QTY
        cq_sub.alignment = ALIGN_CENTER
        cq_sub.border = buat_border(right=SIDE_MED_NAVY, bottom=SIDE_HDR_BTM)
        catat_lebar(lebar_kolom, c_q_idx, "TOTAL QTY", 1.2)

        col_cursor += 2

    cols_n_25 = [v["nilai"] for v in peta_kolom_bulanan.values() if v["thn"] == 2025]
    cols_n_26 = [v["nilai"] for v in peta_kolom_bulanan.values() if v["thn"] == 2026]

    baris_mulai = 9
    for rank_idx, item in enumerate(rekap_depo, start=1):
        r = baris_mulai + rank_idx - 1
        depo_code = item["kode"]
        depo_nama = item["nama"]
        r_tot_sheet = baris_grand_total_cabang[depo_code]

        fill_baris = FILL_ZEBRA if rank_idx % 2 == 0 else FILL_PUTIH
        ws.row_dimensions[r].height = 20

        fill_rank = FILL_RANK_1 if rank_idx == 1 else (FILL_RANK_2 if rank_idx == 2 else (FILL_RANK_3 if rank_idx == 3 else fill_baris))

        c_rk = ws.cell(row=r, column=1, value=rank_idx)
        c_rk.font = FONT_DATA_BOLD if rank_idx <= 3 else FONT_DATA
        c_rk.fill = fill_rank
        c_rk.alignment = ALIGN_CENTER
        c_rk.number_format = FMT_INT
        c_rk.border = buat_border(left=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 1, str(rank_idx))

        c_kd = ws.cell(row=r, column=2, value=depo_code)
        c_kd.font = FONT_DATA_BOLD
        c_kd.fill = fill_rank if rank_idx <= 3 else fill_baris
        c_kd.alignment = ALIGN_CENTER
        c_kd.border = buat_border()
        catat_lebar(lebar_kolom, 2, depo_code)

        c_nm = ws.cell(row=r, column=3, value=depo_nama)
        c_nm.font = FONT_DATA_BOLD if rank_idx <= 3 else FONT_DATA
        c_nm.fill = fill_rank if rank_idx <= 3 else fill_baris
        c_nm.alignment = ALIGN_LEFT
        c_nm.border = buat_border(right=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 3, depo_nama)

        formula_n_25 = f"=MAX({','.join(f'{c}{r}' for c in cols_n_25)})" if cols_n_25 else "0"
        c_n25 = ws.cell(row=r, column=4, value=formula_n_25)
        c_n25.font = FONT_VAL_2025 if item["max_n_25"] > 0 else FONT_MUTED
        c_n25.fill = FILL_SUB_2025 if item["max_n_25"] > 0 else fill_baris
        c_n25.alignment = ALIGN_RIGHT
        c_n25.number_format = FMT_ANGKA
        c_n25.border = buat_border(left=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 4, format_tampilan_angka(item["max_n_25"]), 1.08)

        c_bn25 = ws.cell(row=r, column=5, value=item["bln_n_25"])
        c_bn25.font = FONT_PEAK_NILAI if item["max_n_25"] > 0 else FONT_MUTED
        c_bn25.fill = FILL_PEAK_NILAI if item["max_n_25"] > 0 else fill_baris
        c_bn25.alignment = ALIGN_CENTER
        c_bn25.border = buat_border()
        catat_lebar(lebar_kolom, 5, item["bln_n_25"])

        if item["key_n_25"] and item["key_n_25"] in peta_kolom_bulanan:
            col_q_25_peak = peta_kolom_bulanan[item["key_n_25"]]["qty"]
            formula_q_25 = f"={col_q_25_peak}{r}"
        else:
            formula_q_25 = "0"

        c_q25 = ws.cell(row=r, column=6, value=formula_q_25)
        c_q25.font = FONT_PEAK_QTY if item["max_n_25"] > 0 else FONT_MUTED
        c_q25.fill = FILL_QTY_SOFT if item["max_n_25"] > 0 else fill_baris
        c_q25.alignment = ALIGN_RIGHT
        c_q25.number_format = FMT_QTY
        c_q25.border = buat_border()
        catat_lebar(lebar_kolom, 6, format_tampilan_angka(item["qty_peak_25"]), 1.08)

        c_bq25 = ws.cell(row=r, column=7, value=item["bln_n_25"])
        c_bq25.font = FONT_PEAK_QTY if item["max_n_25"] > 0 else FONT_MUTED
        c_bq25.fill = FILL_PEAK_QTY if item["max_n_25"] > 0 else fill_baris
        c_bq25.alignment = ALIGN_CENTER
        c_bq25.border = buat_border(right=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 7, item["bln_n_25"])

        formula_n_26 = f"=MAX({','.join(f'{c}{r}' for c in cols_n_26)})" if cols_n_26 else "0"
        c_n26 = ws.cell(row=r, column=8, value=formula_n_26)
        c_n26.font = FONT_VAL_2026 if item["max_n_26"] > 0 else FONT_MUTED
        c_n26.fill = FILL_SUB_2026 if item["max_n_26"] > 0 else fill_baris
        c_n26.alignment = ALIGN_RIGHT
        c_n26.number_format = FMT_ANGKA
        c_n26.border = buat_border(left=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 8, format_tampilan_angka(item["max_n_26"]), 1.08)

        c_bn26 = ws.cell(row=r, column=9, value=item["bln_n_26"])
        c_bn26.font = FONT_PEAK_NILAI if item["max_n_26"] > 0 else FONT_MUTED
        c_bn26.fill = FILL_PEAK_NILAI if item["max_n_26"] > 0 else fill_baris
        c_bn26.alignment = ALIGN_CENTER
        c_bn26.border = buat_border()
        catat_lebar(lebar_kolom, 9, item["bln_n_26"])

        if item["key_n_26"] and item["key_n_26"] in peta_kolom_bulanan:
            col_q_26_peak = peta_kolom_bulanan[item["key_n_26"]]["qty"]
            formula_q_26 = f"={col_q_26_peak}{r}"
        else:
            formula_q_26 = "0"

        c_q26 = ws.cell(row=r, column=10, value=formula_q_26)
        c_q26.font = FONT_PEAK_QTY if item["max_n_26"] > 0 else FONT_MUTED
        c_q26.fill = FILL_QTY_SOFT if item["max_n_26"] > 0 else fill_baris
        c_q26.alignment = ALIGN_RIGHT
        c_q26.number_format = FMT_QTY
        c_q26.border = buat_border()
        catat_lebar(lebar_kolom, 10, format_tampilan_angka(item["qty_peak_26"]), 1.08)

        c_bq26 = ws.cell(row=r, column=11, value=item["bln_n_26"])
        c_bq26.font = FONT_PEAK_QTY if item["max_n_26"] > 0 else FONT_MUTED
        c_bq26.fill = FILL_PEAK_QTY if item["max_n_26"] > 0 else fill_baris
        c_bq26.alignment = ALIGN_CENTER
        c_bq26.border = buat_border(right=SIDE_MED_NAVY)
        catat_lebar(lebar_kolom, 11, item["bln_n_26"])

        col_cursor = 12
        for info_file in daftar_file:
            m_key = info_file["key"]
            thn = info_file["tahun"]
            n_val = item["bulanan"][m_key]["nilai"]
            q_val = item["bulanan"][m_key]["qty"]

            col_n_ref = peta_ref_semua_cabang[depo_code][m_key]["nilai"]
            col_q_ref = peta_ref_semua_cabang[depo_code][m_key]["qty"]

            rumus_n = f"='{depo_code}'!{col_n_ref}{r_tot_sheet}"
            rumus_q = f"='{depo_code}'!{col_q_ref}{r_tot_sheet}"

            if thn == 2025:
                is_peak_month = (item["key_n_25"] == m_key) and (item["max_n_25"] > 0)
            else:
                is_peak_month = (item["key_n_26"] == m_key) and (item["max_n_26"] > 0)

            cn = ws.cell(row=r, column=col_cursor, value=rumus_n)
            cn.alignment = ALIGN_RIGHT
            cn.number_format = FMT_ANGKA
            cn.border = buat_border(left=SIDE_MED_NAVY)
            if is_peak_month:
                cn.font = FONT_PEAK_NILAI
                cn.fill = FILL_PEAK_NILAI
            else:
                cn.font = FONT_DATA_BOLD if n_val > 0 else FONT_MUTED
                cn.fill = fill_baris
            catat_lebar(lebar_kolom, col_cursor, format_tampilan_angka(n_val))

            cq = ws.cell(row=r, column=col_cursor + 1, value=rumus_q)
            cq.alignment = ALIGN_RIGHT
            cq.number_format = FMT_QTY
            cq.border = buat_border(right=SIDE_MED_NAVY)
            if is_peak_month:
                cq.font = FONT_PEAK_QTY
                cq.fill = FILL_PEAK_QTY
            else:
                cq.font = FONT_DATA if q_val > 0 else FONT_MUTED
                cq.fill = fill_baris
            catat_lebar(lebar_kolom, col_cursor + 1, format_tampilan_angka(q_val))

            col_cursor += 2

    baris_akhir_data = baris_mulai + len(rekap_depo) - 1
    r_tot = baris_akhir_data + 1
    ws.row_dimensions[r_tot].height = 24

    ws.merge_cells(start_row=r_tot, start_column=1, end_row=r_tot, end_column=3)
    ct_lbl = ws.cell(row=r_tot, column=1, value="TOTAL SELURUH DEPO")
    ct_lbl.font = FONT_TOTAL
    ct_lbl.fill = FILL_TOTAL
    ct_lbl.alignment = ALIGN_CENTER
    for cc in range(1, 4):
        ws.cell(row=r_tot, column=cc).fill = FILL_TOTAL
        ws.cell(row=r_tot, column=cc).border = buat_border(
            left=SIDE_MED_NAVY if cc == 1 else SIDE_THIN,
            right=SIDE_MED_NAVY if cc == 3 else SIDE_THIN,
            top=SIDE_HDR_BTM, bottom=SIDE_DOUBLE,
        )

    formula_tot_n25 = f"=MAX({','.join(f'{c}{r_tot}' for c in cols_n_25)})" if cols_n_25 else "0"
    formula_tot_q25 = f"={peta_kolom_bulanan[bln_peak_25_key]['qty']}{r_tot}" if bln_peak_25_key else "0"
    qty_peak_tot_25 = tot_per_bln[bln_peak_25_key]["qty"] if bln_peak_25_key else 0.0

    formula_tot_n26 = f"=MAX({','.join(f'{c}{r_tot}' for c in cols_n_26)})" if cols_n_26 else "0"
    formula_tot_q26 = f"={peta_kolom_bulanan[bln_peak_26_key]['qty']}{r_tot}" if bln_peak_26_key else "0"
    qty_peak_tot_26 = tot_per_bln[bln_peak_26_key]["qty"] if bln_peak_26_key else 0.0

    tot_meta = [
        (4, formula_tot_n25, FMT_ANGKA, ALIGN_RIGHT, FILL_SUB_2025, SIDE_MED_NAVY, SIDE_THIN),
        (5, bln_peak_25_lbl, "@", ALIGN_CENTER, FILL_SUB_2025, SIDE_THIN, SIDE_THIN),
        (6, formula_tot_q25, FMT_QTY, ALIGN_RIGHT, FILL_QTY_SOFT, SIDE_THIN, SIDE_THIN),
        (7, bln_peak_25_lbl, "@", ALIGN_CENTER, FILL_TOTAL, SIDE_THIN, SIDE_MED_NAVY),
        (8, formula_tot_n26, FMT_ANGKA, ALIGN_RIGHT, FILL_SUB_2026, SIDE_MED_NAVY, SIDE_THIN),
        (9, bln_peak_26_lbl, "@", ALIGN_CENTER, FILL_SUB_2026, SIDE_THIN, SIDE_THIN),
        (10, formula_tot_q26, FMT_QTY, ALIGN_RIGHT, FILL_QTY_SOFT, SIDE_THIN, SIDE_THIN),
        (11, bln_peak_26_lbl, "@", ALIGN_CENTER, FILL_TOTAL, SIDE_THIN, SIDE_MED_NAVY),
    ]
    for cc, val, num_fmt, align, fill_c, s_left, s_right in tot_meta:
        cell = ws.cell(row=r_tot, column=cc, value=val)
        cell.font = FONT_TOTAL
        cell.fill = fill_c
        cell.alignment = align
        if num_fmt != "@":
            cell.number_format = num_fmt
        cell.border = buat_border(left=s_left, right=s_right, top=SIDE_HDR_BTM, bottom=SIDE_DOUBLE)

    catat_lebar(lebar_kolom, 4, format_tampilan_angka(bln_peak_25_val), 1.1)
    catat_lebar(lebar_kolom, 6, format_tampilan_angka(qty_peak_tot_25), 1.1)
    catat_lebar(lebar_kolom, 8, format_tampilan_angka(bln_peak_26_val), 1.1)
    catat_lebar(lebar_kolom, 10, format_tampilan_angka(qty_peak_tot_26), 1.1)

    col_cursor = 12
    for info_file in daftar_file:
        m_key = info_file["key"]
        thn = info_file["tahun"]
        col_n_let = get_column_letter(col_cursor)
        col_q_let = get_column_letter(col_cursor + 1)

        if thn == 2025:
            is_top_bln = (m_key == bln_peak_25_key) and (bln_peak_25_val > 0)
        else:
            is_top_bln = (m_key == bln_peak_26_key) and (bln_peak_26_val > 0)

        ctn = ws.cell(row=r_tot, column=col_cursor, value=f"=SUM({col_n_let}{baris_mulai}:{col_n_let}{baris_akhir_data})")
        ctn.font = FONT_PEAK_NILAI if is_top_bln else FONT_TOTAL
        ctn.fill = FILL_PEAK_NILAI if is_top_bln else FILL_SUBHDR_NILAI
        ctn.alignment = ALIGN_RIGHT
        ctn.number_format = FMT_ANGKA
        ctn.border = buat_border(left=SIDE_MED_NAVY, top=SIDE_HDR_BTM, bottom=SIDE_DOUBLE)
        catat_lebar(lebar_kolom, col_cursor, format_tampilan_angka(tot_per_bln[m_key]["nilai"]), 1.1)

        ctq = ws.cell(row=r_tot, column=col_cursor + 1, value=f"=SUM({col_q_let}{baris_mulai}:{col_q_let}{baris_akhir_data})")
        ctq.font = FONT_PEAK_QTY if is_top_bln else FONT_TOTAL
        ctq.fill = FILL_PEAK_QTY if is_top_bln else FILL_SUBHDR_QTY
        ctq.alignment = ALIGN_RIGHT
        ctq.number_format = FMT_QTY
        ctq.border = buat_border(right=SIDE_MED_NAVY, top=SIDE_HDR_BTM, bottom=SIDE_DOUBLE)
        catat_lebar(lebar_kolom, col_cursor + 1, format_tampilan_angka(tot_per_bln[m_key]["qty"]), 1.1)

        col_cursor += 2

    ws.freeze_panes = "D9"
    ws.auto_filter.ref = f"A8:{get_column_letter(col_cursor - 1)}{baris_akhir_data}"
    terapkan_autofit(ws, lebar_kolom, min_width=9.0, max_width=38.0)

def main() -> None:
    print("=" * 75)
    print("COMBINE STOK: KOMPARASI REKOR DEPO (2025 vs 2026) -> Combine_All.xlsx")
    print("=" * 75)
    print(f"Folder Sumber : {FOLDER_INPUT}")
    print(f"File Output   : {FILE_OUTPUT.name}\n")

    daftar_file = kumpulkan_file_terurut(FOLDER_INPUT)
    if not daftar_file:
        print("[PERINGATAN] Tidak ditemukan file Excel berpola 'YYYY MM' di folder ini.")
        return

    print(f"Ditemukan {len(daftar_file)} file terurut kronologis:")
    print("  -> " + ", ".join(f["label"] for f in daftar_file) + "\n")

    urutan_barang, master_items, data_cabang = muat_seluruh_data(daftar_file)
    if not urutan_barang:
        print("[PERINGATAN] Tidak ada data yang berhasil dibaca.")
        return

    print(f"\nTotal master barang unik : {len(urutan_barang):,} SKU")
    print("Menyusun sheet masing-masing cabang...")

    wb = Workbook()
    wb.remove(wb.active)

    peta_ref_semua_cabang = {}
    baris_grand_total_cabang = {}

    for cabang, daftar_gudang in MAPPING_CABANG.items():
        print(f"  -> Sheet {cabang} ({DEPO_INFO[cabang]['nama']}) ...")
        peta_ref, r_tot = bangun_sheet_cabang(
            wb=wb,
            cabang=cabang,
            daftar_gudang=daftar_gudang,
            daftar_file=daftar_file,
            urutan_barang=urutan_barang,
            master_items=master_items,
            data_cabang=data_cabang,
        )
        peta_ref_semua_cabang[cabang] = peta_ref
        baris_grand_total_cabang[cabang] = r_tot

    print("\nMenyusun Sheet All (Komparasi Terpisah Rekor 2025 vs 2026)...")
    bangun_sheet_all_pisah_tahun(
        wb=wb,
        daftar_file=daftar_file,
        data_cabang=data_cabang,
        urutan_barang=urutan_barang,
        peta_ref_semua_cabang=peta_ref_semua_cabang,
        baris_grand_total_cabang=baris_grand_total_cabang,
    )

    wb.save(FILE_OUTPUT)
    print("\n" + "=" * 75)
    print(f"SELESAI! File berhasil disimpan: {FILE_OUTPUT}")
    print("=" * 75)


if __name__ == "__main__":
    main()
    input("\nTekan Enter untuk keluar...")