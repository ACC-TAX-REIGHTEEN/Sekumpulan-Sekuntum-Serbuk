import os
import re
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FOLDER_INPUT = Path(__file__).resolve().parent
FOLDER_OUTPUT = FOLDER_INPUT / "Hasil Ekstrak"
EKSTENSI_VALID = {".xlsx", ".xls", ".xlsm"}

KOLOM_DASAR = ["No. Barang", "Deskripsi Barang", "Biaya Rata-rata"]

MAPPING_CABANG = {
    "SMG": [
        "2FIX",
        "GENUK B",
        "GRSK GENUK",
        "GUDANG P",
        "GUDANG RUSAK",
        "GUDANG SO",
        "MATARAM",
        "TUGU",
    ],
    "PA": [
        "GRSK PATI",
        "GSO PATI",
        "PATI KUDUS",
    ],
    "PWT": [
        "GRSK PWT",
        "GSO PWT",
        "PURWOKERTO",
    ],
    "TGL": [
        "GRSK TGL",
        "TEGAL",
    ],
    "SL": [
        "GRSK SOLO",
        "GRSK SOLO 2",
        "GSO SOLO",
        "SOLO BARU",
        "SOLO",
    ],
    "MGL": [
        "GRSK MGL",
        "MGL",
        "REPACK MGL",
    ],
    "YY": [
        "GRSK YY",
        "JOGJA",
        "JOGJA NEW",
        "REPACK YY",
    ],
    "MKS": [
        "GRSK MKS",
        "MAKASAR",
    ],
    "KDI": [
        "GRSK KDR",
        "KENDARI",
    ],
    "PLU": [
        "GRSK PALU",
        "PALU",
    ],
}

REGEX_RIBUAN_ID = re.compile(r"^-?\d{1,3}(\.\d{3})+$")

def baca_excel_aman(file_path: Path) -> pd.DataFrame:
    ext = file_path.suffix.lower()
    engines = ["calamine", "xlrd", "openpyxl"] if ext == ".xls" else ["calamine", "openpyxl"]

    last_error = None
    for engine in engines:
        try:
            df = pd.read_excel(file_path, sheet_name=0, header=0, dtype=object, engine=engine)
            return df
        except Exception as err:
            last_error = err

    raise RuntimeError(f"Gagal membaca {file_path.name} dengan semua engine. Error terakhir: {last_error}")


def bersihkan_teks(val) -> str:
    if val is None or pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    teks = str(val).replace("\xa0", " ").strip()
    return teks.lstrip("'`").strip()


def parse_angka(val) -> float:
    if val is None or pd.isna(val):
        return 0.0

    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)

    s = str(val).replace("\xa0", "").strip()
    s = s.lstrip("'`").strip()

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
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif ada_koma:
        if s.count(",") > 1:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif ada_titik:
        if REGEX_RIBUAN_ID.match(s):
            s = s.replace(".", "")
        
    try:
        hasil = float(s)
        return -hasil if negatif else hasil
    except ValueError:
        return 0.0


def bangun_peta_kolom(columns) -> dict:
    peta = {}
    for col in columns:
        kunci = str(col).replace("\xa0", " ").strip().upper()
        if kunci not in peta:
            peta[kunci] = col
    return peta

def proses_file(file_path: Path, folder_output: Path) -> None:
    print(f"\nMemproses file: {file_path.name}")
    df = baca_excel_aman(file_path)

    peta_kolom = bangun_peta_kolom(df.columns)

    for kol in KOLOM_DASAR:
        if kol.upper() not in peta_kolom:
            print(f"  [PERINGATAN] Kolom dasar '{kol}' tidak ditemukan di {file_path.name}. File dilewati.")
            return

    col_no = peta_kolom["NO. BARANG"]
    col_desc = peta_kolom["DESKRIPSI BARANG"]
    col_biaya = peta_kolom["BIAYA RATA-RATA"]

    df_bersih = df[
        df[col_no].notna() | df[col_desc].notna()
    ].copy().reset_index(drop=True)

    list_no = [bersihkan_teks(v) for v in df_bersih[col_no]]
    list_desc = [bersihkan_teks(v) for v in df_bersih[col_desc]]
    list_biaya = [parse_angka(v) for v in df_bersih[col_biaya]]

    indeks_valid = [
        i for i in range(len(df_bersih))
        if list_no[i] != "" or list_desc[i] != ""
    ]

    font_header = Font(name="Arial", size=8, bold=True, color="000080")
    font_data = Font(name="Arial", size=8, bold=False, color="000000")

    align_header_center = Alignment(horizontal="center", vertical="top", wrap_text=True)
    align_header_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    align_text = Alignment(horizontal="left", vertical="center")
    align_num = Alignment(horizontal="right", vertical="center")

    border_header = Border(bottom=Side(style="thin", color="000080"))
    format_angka = "#,##0.00"

    wb = Workbook()
    wb.remove(wb.active)

    kolom_tidak_ditemukan = {}

    for nama_sheet, daftar_gudang in MAPPING_CABANG.items():
        ws = wb.create_sheet(title=nama_sheet)
        ws.views.sheetView[0].showGridLines = True

        headers = [
            "No. Barang",
            "Deskripsi Barang",
            "Biaya Rata-rata",
            "NILAI",
            "TOTAL QTY",
            *daftar_gudang,
        ]

        ws.row_dimensions[1].height = 24
        for col_idx, header_text in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header_text)
            cell.font = font_header
            cell.border = border_header
            cell.alignment = align_header_center if col_idx == 1 else align_header_left

        data_gudang = []
        missing_di_sheet = []
        for nama_gudang in daftar_gudang:
            kunci = nama_gudang.strip().upper()
            if kunci in peta_kolom:
                col_asli = peta_kolom[kunci]
                nilai_kolom = [parse_angka(v) for v in df_bersih[col_asli]]
            else:
                nilai_kolom = [0.0] * len(df_bersih)
                missing_di_sheet.append(nama_gudang)
            data_gudang.append(nilai_kolom)

        if missing_di_sheet:
            kolom_tidak_ditemukan[nama_sheet] = missing_di_sheet

        col_awal_qty = get_column_letter(6) 
        col_akhir_qty = get_column_letter(5 + len(daftar_gudang))

        for excel_row, idx_df in enumerate(indeks_valid, start=2):
            c_no = ws.cell(row=excel_row, column=1, value=list_no[idx_df])
            c_no.font = font_data
            c_no.alignment = align_text
            c_no.number_format = "@"

            c_desc = ws.cell(row=excel_row, column=2, value=list_desc[idx_df])
            c_desc.font = font_data
            c_desc.alignment = align_text

            c_biaya = ws.cell(row=excel_row, column=3, value=list_biaya[idx_df])
            c_biaya.font = font_data
            c_biaya.alignment = align_num
            c_biaya.number_format = format_angka

            c_nilai = ws.cell(row=excel_row, column=4, value=f"=C{excel_row}*E{excel_row}")
            c_nilai.font = font_data
            c_nilai.alignment = align_num
            c_nilai.number_format = format_angka

            c_qty = ws.cell(
                row=excel_row,
                column=5,
                value=f"=SUM({col_awal_qty}{excel_row}:{col_akhir_qty}{excel_row})",
            )
            c_qty.font = font_data
            c_qty.alignment = align_num
            c_qty.number_format = format_angka

            for offset, nilai_kolom in enumerate(data_gudang):
                c_gd = ws.cell(row=excel_row, column=6 + offset, value=nilai_kolom[idx_df])
                c_gd.font = font_data
                c_gd.alignment = align_num
                c_gd.number_format = format_angka

        lebar_tetap = {
            1: 15,  
            2: 34,  
            3: 14, 
            4: 16,  
            5: 13, 
        }
        for col_idx in range(1, len(headers) + 1):
            col_letter = get_column_letter(col_idx)
            if col_idx in lebar_tetap:
                ws.column_dimensions[col_letter].width = lebar_tetap[col_idx]
            else:
                ws.column_dimensions[col_letter].width = 12

        ws.freeze_panes = "A2"

    folder_output.mkdir(parents=True, exist_ok=True)
    output_path = folder_output / f"{file_path.stem}.xlsx"
    wb.save(output_path)

    print(f"  [OK] Tersimpan -> {output_path.relative_to(FOLDER_INPUT)}")
    if kolom_tidak_ditemukan:
        print("  [INFO] Kolom tidak ditemukan di file sumber (otomatis diisi 0,00):")
        for sh, cols in kolom_tidak_ditemukan.items():
            print(f"         - {sh}: {', '.join(cols)}")


def main() -> None:
    print("=" * 65)
    print("EKSTRAKTOR DATA STOK PER CABANG")
    print("=" * 65)
    print(f"Folder Sumber : {FOLDER_INPUT}")
    print(f"Folder Output : {FOLDER_OUTPUT}")

    daftar_file = sorted(
        f for f in FOLDER_INPUT.iterdir()
        if f.is_file()
        and f.suffix.lower() in EKSTENSI_VALID
        and not f.name.startswith("~$")
    )

    if not daftar_file:
        print("\n[PERINGATAN] Tidak ada file Excel (.xlsx/.xls/.xlsm) di folder ini.")
        return

    print(f"\nDitemukan {len(daftar_file)} file Excel.")

    sukses = 0
    gagal = 0
    for file_path in daftar_file:
        try:
            proses_file(file_path, FOLDER_OUTPUT)
            sukses += 1
        except Exception as err:
            gagal += 1
            print(f"  [ERROR] Gagal memproses {file_path.name}: {err}")

    print("\n" + "=" * 65)
    print(f"PROSES SELESAI | Berhasil: {sukses} file | Gagal: {gagal} file")
    print("=" * 65)


if __name__ == "__main__":
    main()
    input("\nTekan Enter untuk keluar...")