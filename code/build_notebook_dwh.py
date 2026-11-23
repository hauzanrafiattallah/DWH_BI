"""Bangun notebook dari sel Markdown dan kode di bawah ini."""

import json
from pathlib import Path

cells = []


# Simpan narasi dengan pengenal yang stabil untuk setiap sel.
def md(cell_id, source):
    cells.append(dict(cell_type="markdown", id=cell_id, metadata={}, source=source.splitlines(True)))


# Periksa sintaks Python sebelum menyimpan sel kode.
def code(cell_id, source):
    compile(source, cell_id, "exec")
    cells.append(dict(cell_type="code", id=cell_id, metadata={}, source=source.splitlines(True),
                      execution_count=None, outputs=[]))

md("2c30e369", r'''# Gudang data inovasi dan kewirausahaan FIF

Tiga CSV hasil ETL di `output/` menjadi sumber sembilan tabel dimensi dan empat tabel fakta. Tabel disimpan di `output/datawarehouse/` dalam format CSV dan Excel. Buku kerja `excel/star_schema_fif_inovasi.xlsx` menjadi masukan untuk impor BigQuery.''')

md("1123deeb", r'''## 0. Inisialisasi

### 0.1 Pustaka pengolahan data

Pandas mengolah data tabular dan openpyxl menulis hasil transformasi ke Excel.''')

code("598c7239", r'''# Standard library
import pathlib
import datetime

# Data processing
import pandas as pd
import numpy as np

# Excel export
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

from html import escape
from IPython.display import display

# Sajikan tabel dengan judul, label kolom, dan ruang gulir untuk kolom yang lebar.
def tampilkan_tabel(data, judul):
    tabel = data.copy()
    tabel.columns = [str(k).replace("_", " ").capitalize() for k in tabel.columns]
    gaya = (
        tabel.style.hide(axis="index")
        .format(na_rep="—", precision=2, decimal=",", escape="html")
        .set_caption(escape(judul))
        .set_table_styles([
            {"selector": "caption", "props": "caption-side:top;text-align:left;font-weight:600;padding:8px 0"},
            {"selector": "th", "props": "position:sticky;top:0;background:#244667;color:white;text-align:left;padding:7px 10px"},
            {"selector": "td", "props": "color:#172e42;background:#fff;padding:6px 10px;vertical-align:top;border-bottom:1px solid #d6e1ea;min-width:5em;max-width:32em;white-space:normal;overflow-wrap:anywhere"},
            {"selector": "tbody tr:nth-child(even) td", "props": "background:#eef4f8"},
        ])
    )
    html = '<div style="max-width:100%;max-height:32rem;overflow:auto">' + gaya.to_html() + '</div>'
    display({"text/html": html, "text/plain": judul + "\n" + tabel.to_string(index=False)}, raw=True)''')

md("4bcec7bf", r'''### 0.2 Lokasi data dan hasil ekspor

Lokasi CSV hasil ETL dan folder keluaran ditentukan relatif terhadap akar proyek.''')

code("39f30301", r'''# Root project
ROOT = pathlib.Path.cwd().resolve()
if not (ROOT / "output").is_dir():
    ROOT = ROOT.parent
OUT_CLEAN = ROOT / "output"                  # CSV bersih dari ETL pipeline
DWH = ROOT / "output" / "datawarehouse"     # folder DWH utama
DIM_DIR = DWH / "dimensions"                # subfolder dimensi
FACT_DIR = DWH / "facts"                    # subfolder fakta
XL_DIR = DWH / "excel"                      # subfolder excel

# Pastikan semua folder ada
for folder in [DWH, DIM_DIR, FACT_DIR, XL_DIR]:
    folder.mkdir(parents=True, exist_ok=True)

print(f"Folder keluaran: {DWH.relative_to(ROOT)}")''')

md("18bf3b48", r'''### 0.3 Pembacaan CSV hasil ETL

Tiga berkas CSV bersih menyediakan data KI, startup, dan peserta inkubasi.''')

code("5cfdc6b5", r'''# Load 3 dataset bersih
df_ki  = pd.read_csv(OUT_CLEAN / "clean_data_ki_fif.csv")
df_st  = pd.read_csv(OUT_CLEAN / "clean_data_startup_fif.csv")
df_ink = pd.read_csv(OUT_CLEAN / "clean_peserta_inkubasi_fif.csv")

sumber = [("Kekayaan intelektual", df_ki), ("Startup", df_st), ("Peserta inkubasi", df_ink)]
tampilkan_tabel(pd.DataFrame(
    [(nama, len(df), len(df.columns)) for nama, df in sumber],
    columns=["Sumber data", "Jumlah baris", "Jumlah kolom"],
), "Ukuran tabel sumber")''')

md("b9db2939", r'''### 0.4 Pra-proses Tipe Data

Nilai boolean, NIM, dan nomor batch diseragamkan sebelum pembentukan tabel.''')

code("eeae7819", r'''# KI: konversi boolean yang terbaca sebagai string/object
bool_map = {"True": True, "False": False, True: True, False: False}
df_ki["sudah_di_aplikasikan"]       = df_ki["sudah_di_aplikasikan"].map(bool_map)
df_ki["sudah_di_komersialisasikan"] = df_ki["sudah_di_komersialisasikan"].map(bool_map)
df_ki["flag_aplikasi_tanpa_objek"]  = df_ki["flag_aplikasi_tanpa_objek"].astype(bool)

# Inkubasi: NIM dari float → string bersih
df_ink["nim"] = df_ink["nim"].apply(
    lambda x: str(int(x)) if pd.notna(x) else None
)
df_ink["flag_nim_duplikat"] = df_ink["flag_nim_duplikat"].astype(bool)

# Startup: batch dari float → Int64 (nullable integer)
df_st["batch"] = df_st["batch"].astype("Int64")

for nama, df in sumber:
    tipe = df.dtypes.astype(str).rename_axis("Kolom").reset_index(name="Tipe data")
    tampilkan_tabel(tipe, f"Tipe data kolom — {nama}")''')

md("0bf69970", r'''### 0.5 Penyimpanan tabel

Fungsi berikut menyimpan CSV, mengatur format lembar Excel, dan menyusun buku kerja gabungan.''')

code("c0985a7d", r'''# HELPER: simpan CSV
# Simpan tabel sebagai CSV tanpa menyertakan indeks baris.
def save_csv(df: pd.DataFrame, folder: pathlib.Path, filename: str) -> pathlib.Path:
    """Simpan DataFrame ke CSV dan cetak konfirmasi."""
    path = folder / filename
    df.to_csv(path, index=False, encoding="utf-8-sig")
    print(f"   CSV  → {path.relative_to(ROOT)}  ({len(df)} baris)")
    return path


# HELPER: styling Excel
# Palet warna tema
THEME = {
    "dim_conformed": "FF7F3E",   # orange  → dimensi conformed
    "dim_local"    : "4CAF50",   # hijau   → dimensi local
    "fact"         : "1E3A5F",   # biru tua → tabel fakta
    "header_text"  : "FFFFFF",   # putih   → teks header
    "alt_row"      : "EAF4FB",   # biru muda → baris ganjil
}

BORDER_THIN = Border(
    left=Side(style="thin", color="BDBDBD"),
    right=Side(style="thin", color="BDBDBD"),
    top=Side(style="thin", color="BDBDBD"),
    bottom=Side(style="thin", color="BDBDBD"),
)


# Atur format kepala tabel dan lebar kolom agar lembar kerja mudah dibaca.
def style_worksheet(ws, header_color: str, freeze: bool = True):
    """
    Terapkan styling ke worksheet openpyxl:
    - Header tebal + fill warna + border
    - Baris alternating fill
    - Auto-width kolom
    - Freeze baris pertama
    """
    header_fill = PatternFill("solid", fgColor=header_color)
    alt_fill    = PatternFill("solid", fgColor=THEME["alt_row"])
    header_font = Font(bold=True, color=THEME["header_text"], size=11)
    normal_font = Font(size=10)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    col_widths = {}

    for row_idx, row in enumerate(ws.iter_rows(), start=1):
        for cell in row:
            # Border semua cell
            cell.border = BORDER_THIN

            if row_idx == 1:
                # Header row
                cell.fill      = header_fill
                cell.font      = header_font
                cell.alignment = center_align
            else:
                # Data rows — alternating
                if row_idx % 2 == 0:
                    cell.fill = alt_fill
                cell.font      = normal_font
                cell.alignment = left_align

            # Hitung lebar kolom ideal
            col_letter = cell.column_letter
            val_len = len(str(cell.value)) if cell.value is not None else 0
            col_widths[col_letter] = max(col_widths.get(col_letter, 10), min(val_len + 4, 50))

    # Terapkan lebar kolom
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    # Freeze row pertama (header)
    if freeze:
        ws.freeze_panes = "A2"


# Tulis data dan keterangan tabel dalam satu berkas Excel.
def save_excel_single(df: pd.DataFrame, folder: pathlib.Path,
                      filename: str, sheet_name: str,
                      header_color: str, table_type: str = ""):
    """Simpan satu DataFrame ke Excel file individual dengan styling."""
    path = folder / filename
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name

    # Tulis data
    for r in dataframe_to_rows(df, index=False, header=True):
        ws.append(r)

    style_worksheet(ws, header_color)

    # Metadata sheet
    ws_meta = wb.create_sheet("_Info")
    ws_meta["A1"] = "Tabel"
    ws_meta["B1"] = sheet_name
    ws_meta["A2"] = "Tipe"
    ws_meta["B2"] = table_type
    ws_meta["A3"] = "Jumlah Baris"
    ws_meta["B3"] = len(df)
    ws_meta["A4"] = "Jumlah Kolom"
    ws_meta["B4"] = len(df.columns)
    ws_meta["A5"] = "Dibuat"
    ws_meta["B5"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws_meta["A6"] = "Kolom"
    ws_meta["B6"] = ", ".join(df.columns)

    wb.save(path)
    print(f"   XLSX → {path.relative_to(ROOT)}  ({len(df)} baris)")
    return path


# Tambahkan satu tabel ke buku kerja gabungan.
def add_to_master_wb(wb_master, df: pd.DataFrame, sheet_name: str, header_color: str):
    """Tambahkan sheet ke workbook master."""
    ws = wb_master.create_sheet(title=sheet_name)
    for r in dataframe_to_rows(df, index=False, header=True):
        ws.append(r)
    style_worksheet(ws, header_color)''')

md("0a1b4b73", r'''## 1. Tabel dimensi

Kunci pengganti menghubungkan catatan fakta dengan dimensi waktu, inovasi, program studi, mitra, dan dimensi khusus tiap proses.''')

md("9d78065d", r'''### 1.1 `dim_waktu` — Dimensi Waktu Akademik _(Conformed — BP1, BP3, BP4, BP5)_

Setiap tahun pada data startup dipetakan ke semester ganjil dan genap.''')

code("4f19c2ff", r'''# dim_waktu
# Sumber: derived dari tahun yang ada di data startup & KI
# Grain  : 1 baris = 1 periode semester akademik (Ganjil/Genap)
# Tahun akademik yang diketahui dari data
tahun_list = sorted(df_st["tahun"].dropna().unique().tolist())  # [2025, 2026]

rows_waktu = []
for tahun in tahun_list:
    for semester_no, semester_nama in [(1, "Ganjil"), (2, "Genap")]:
        rows_waktu.append({
            "bulan"           : 1 if semester_no == 1 else 7,
            "semester"        : semester_nama,
            "tahun"           : int(tahun),
            "tahun_akademik"  : f"{tahun}/{tahun + 1}",
            "triwulan"        : "TW1" if semester_no == 1 else "TW3",
        })

dim_waktu = pd.DataFrame(rows_waktu)
# Surrogate key
dim_waktu.insert(0, "id_waktu", range(1, len(dim_waktu) + 1))

tampilkan_tabel(dim_waktu, "Dimensi waktu")
print(f"Ukuran tabel: {len(dim_waktu)} baris dan {len(dim_waktu.columns)} kolom.")''')

md("1381c113", r'''Tabel `dim_waktu` disimpan dalam format CSV dan Excel.''')

code("8e4c93f1", r'''# Simpan dim_waktu
save_csv(dim_waktu, DIM_DIR, "dim_waktu.csv")
save_excel_single(dim_waktu, XL_DIR, "dim_waktu.xlsx",
                  sheet_name="dim_waktu",
                  header_color=THEME["dim_conformed"],
                  table_type="Conformed Dimension")''')

md("8534d87b", r'''### 1.2 `dim_inovasi` — Dimensi Inovasi/KI _(Conformed — BP1, BP3)_

Setiap karya KI diberi kunci untuk menghubungkan inovasi dengan catatan fakta.''')

code("a2751025", r'''# dim_inovasi
# Sumber: df_ki (kolom judul, kategori)
# Grain  : 1 baris = 1 karya inovasi/KI unik
# Bidang inovasi diturunkan dari kategori KI
# Mapping kategori → bidang inovasi
bidang_map = {
    "HAK CIPTA"      : "Perangkat Lunak & Karya Cipta",
    "PATEN"          : "Teknologi & Rekayasa",
    "DESAIN INDUSTRI": "Desain & Estetika Produk",
    "MEREK"          : "Identitas Usaha & Merek",
}

dim_inovasi = df_ki[["no", "judul", "kategori"]].copy()
dim_inovasi = dim_inovasi.rename(columns={
    "no"      : "id_inovasi",
    "judul"   : "judul_inovasi",
    "kategori": "kategori_inovasi",
})
dim_inovasi["bidang_inovasi"] = dim_inovasi["kategori_inovasi"].map(bidang_map)

# Kolom akhir sesuai skema
dim_inovasi = dim_inovasi[["id_inovasi", "judul_inovasi", "kategori_inovasi", "bidang_inovasi"]]

tampilkan_tabel(dim_inovasi.head(5), "Dimensi inovasi (5 baris pertama)")
print(f"Ukuran tabel: {len(dim_inovasi)} baris dan {len(dim_inovasi.columns)} kolom.")
tampilkan_tabel(dim_inovasi["kategori_inovasi"].value_counts().rename_axis("kategori_inovasi").reset_index(name="Jumlah baris"),
                "Distribusi kategori inovasi")''')

md("167551bd", r'''Tabel `dim_inovasi` disimpan dalam format CSV dan Excel.''')

code("0f3178fc", r'''# Simpan dim_inovasi
save_csv(dim_inovasi, DIM_DIR, "dim_inovasi.csv")
save_excel_single(dim_inovasi, XL_DIR, "dim_inovasi.xlsx",
                  sheet_name="dim_inovasi",
                  header_color=THEME["dim_conformed"],
                  table_type="Conformed Dimension")''')

md("91315ef3", r'''### 1.3 `dim_program_studi` — Dimensi Program Studi _(Conformed — BP1, BP3)_

Program studi dan kampus peserta digunakan untuk membentuk dimensi program studi.''')

code("2c94ee49", r'''# dim_program_studi
# Sumber: df_ink (kolom prodi, universitas, fakultas)
# Grain  : 1 baris = 1 kombinasi unik program studi + kampus
# Ambil kombinasi unik prodi × kampus
prodi_uniq = (
    df_ink[["prodi", "fakultas", "universitas"]]
    .drop_duplicates()
    .sort_values(["universitas", "prodi"])
    .reset_index(drop=True)
)

# Mapping jenjang dari nama prodi
# Ambil jenjang pendidikan dari nama program studi.
def parse_jenjang(prodi_nama: str) -> str:
    if prodi_nama.upper().startswith("S1"):
        return "Sarjana (S1)"
    elif prodi_nama.upper().startswith("D4"):
        return "Sarjana Terapan (D4)"
    elif prodi_nama.upper().startswith("S2"):
        return "Magister (S2)"
    return "Lainnya"

# Kode prodi: singkatan dari nama prodi
kode_map = {
    "S1 Informatika"              : "IF",
    "S1 Teknologi Informasi"      : "TI",
    "S1 Rekayasa Perangkat Lunak" : "RPL",
    "S1 Sains Data"               : "SD",
}

dim_program_studi = prodi_uniq.copy()
dim_program_studi.insert(0, "id_program_studi", range(1, len(dim_program_studi) + 1))
dim_program_studi["kode_prodi"]  = dim_program_studi["prodi"].map(kode_map).fillna("XX")
dim_program_studi["jenjang"]     = dim_program_studi["prodi"].apply(parse_jenjang)
dim_program_studi["nama_prodi"]  = dim_program_studi["prodi"]
dim_program_studi["kampus"]      = dim_program_studi["universitas"]

dim_program_studi = dim_program_studi[[
    "id_program_studi", "kode_prodi", "nama_prodi",
    "jenjang", "fakultas", "kampus"
]]

tampilkan_tabel(dim_program_studi, "Dimensi program studi")
print(f"Ukuran tabel: {len(dim_program_studi)} baris dan {len(dim_program_studi.columns)} kolom.")''')

md("73aadd97", r'''Tabel `dim_program_studi` disimpan dalam format CSV dan Excel.''')

code("163c9ded", r'''# Simpan dim_program_studi
save_csv(dim_program_studi, DIM_DIR, "dim_program_studi.csv")
save_excel_single(dim_program_studi, XL_DIR, "dim_program_studi.xlsx",
                  sheet_name="dim_program_studi",
                  header_color=THEME["dim_conformed"],
                  table_type="Conformed Dimension")''')

md("befb885b", r'''### 1.4 `dim_mitra` — Dimensi Mitra Industri/Institusi _(Conformed — BP1)_

Nama mitra diambil dari objek aplikasi KI. Sektor, skala, dan wilayah diperkirakan dari informasi yang tersedia.''')

code("49562d75", r'''# dim_mitra
# Sumber: df_ki (kolom objek_pengaplikasian) — setiap entri objek = 1 mitra
# Grain  : 1 baris = 1 mitra/institusi unik
# Note   : Data mitra hanya dari KI yang sudah diaplikasikan
# Mapping sektor dari nama mitra (rule-based sederhana)
# Perkirakan sektor mitra dari kata kunci pada namanya.
def infer_sektor(nama: str) -> str:
    n = nama.lower()
    if any(k in n for k in ["universitas", "telkom", "telu", "mahasiswa", "kampus",
                             "fakultas", "prodi", "akademi", "sekolah tinggi"]):
        return "Pendidikan Tinggi"
    elif any(k in n for k in ["smp", "sd", "sma", "smk", "smk", "sekolah", "tk"]):
        return "Pendidikan Dasar & Menengah"
    elif any(k in n for k in ["pt ", "cv ", "peruri", "ptpn", "palmco", "industri",
                              "manufaktur", "decor", "aiesha", "mobilindo"]):
        return "Industri & Manufaktur"
    elif any(k in n for k in ["pemerintah", "desa", "kelurahan", "kabupaten", "pkk",
                              "bbksda"]):
        return "Pemerintahan & Publik"
    elif any(k in n for k in ["pondok", "pesantren", "yayasan"]):
        return "Sosial & Keagamaan"
    elif any(k in n for k in ["laundry", "warung", "masyarakat", "properti"]):
        return "UMKM & Masyarakat"
    return "Lainnya"

# Petakan sektor mitra ke perkiraan skala organisasi.
def infer_skala(sektor: str) -> str:
    if sektor in ("Industri & Manufaktur",):
        return "Besar"
    elif sektor in ("Pendidikan Tinggi", "Pemerintahan & Publik"):
        return "Menengah"
    return "Kecil"

# Kenali wilayah mitra dari nama yang tercatat.
def infer_wilayah(nama: str) -> str:
    n = nama.lower()
    if any(k in n for k in ["surabaya", "jatim", "jawa timur"]):
        return "Jawa Timur"
    elif any(k in n for k in ["bandung", "pangandaran", "garut", "nagreg",
                              "cimaragas", "banjarsari", "cipamokolan"]):
        return "Jawa Barat"
    elif any(k in n for k in ["jakarta"]):
        return "DKI Jakarta"
    return "Tidak Diketahui"

# Kumpulkan semua nama mitra dari objek_pengaplikasian (non-null)
mitra_raw = (
    df_ki["objek_pengaplikasian"]
    .dropna()
    .unique()
    .tolist()
)

rows_mitra = []
for nama in sorted(mitra_raw):
    sektor = infer_sektor(nama)
    rows_mitra.append({
        "nama_mitra"    : nama,
        "sektor_industri": sektor,
        "skala_mitra"   : infer_skala(sektor),
        "wilayah"       : infer_wilayah(nama),
    })

dim_mitra = pd.DataFrame(rows_mitra)
dim_mitra.insert(0, "id_mitra", range(1, len(dim_mitra) + 1))

tampilkan_tabel(dim_mitra, "Dimensi mitra")
print(f"Ukuran tabel: {len(dim_mitra)} baris dan {len(dim_mitra.columns)} kolom.")
tampilkan_tabel(dim_mitra["sektor_industri"].value_counts().rename_axis("sektor_industri").reset_index(name="Jumlah baris"),
                "Distribusi sektor")''')

md("2cf0cee7", r'''Tabel `dim_mitra` disimpan dalam format CSV dan Excel.''')

code("14469e78", r'''# Simpan dim_mitra
save_csv(dim_mitra, DIM_DIR, "dim_mitra.csv")
save_excel_single(dim_mitra, XL_DIR, "dim_mitra.xlsx",
                  sheet_name="dim_mitra",
                  header_color=THEME["dim_conformed"],
                  table_type="Conformed Dimension")''')

md("71a4e72c", r'''### 1.5 `dim_jenis_ki` — Dimensi Jenis KI _(Local — BP4)_

Daftar jenis KI digunakan untuk mengelompokkan karya menurut kategori pendaftarannya.''')

code("108c6e48", r'''# dim_jenis_ki
# Sumber: statis — 4 jenis KI yang diakui DJKI
# Grain  : 1 baris = 1 jenis KI
dim_jenis_ki = pd.DataFrame([
    {
        "id_jenis_ki" : 1,
        "kode_jenis"  : "HC",
        "nama_jenis_ki": "HAK CIPTA",
        "dasar_hukum" : "UU No. 28 Tahun 2014 tentang Hak Cipta",
    },
    {
        "id_jenis_ki" : 2,
        "kode_jenis"  : "PAT",
        "nama_jenis_ki": "PATEN",
        "dasar_hukum" : "UU No. 13 Tahun 2016 tentang Paten",
    },
    {
        "id_jenis_ki" : 3,
        "kode_jenis"  : "DI",
        "nama_jenis_ki": "DESAIN INDUSTRI",
        "dasar_hukum" : "UU No. 31 Tahun 2000 tentang Desain Industri",
    },
    {
        "id_jenis_ki" : 4,
        "kode_jenis"  : "MRK",
        "nama_jenis_ki": "MEREK",
        "dasar_hukum" : "UU No. 20 Tahun 2016 tentang Merek dan Indikasi Geografis",
    },
])

tampilkan_tabel(dim_jenis_ki, "Dimensi jenis KI")''')

md("7545a4c9", r'''Tabel `dim_jenis_ki` disimpan dalam format CSV dan Excel.''')

code("e58e4cba", r'''# Simpan dim_jenis_ki
save_csv(dim_jenis_ki, DIM_DIR, "dim_jenis_ki.csv")
save_excel_single(dim_jenis_ki, XL_DIR, "dim_jenis_ki.xlsx",
                  sheet_name="dim_jenis_ki",
                  header_color=THEME["dim_local"],
                  table_type="Local Dimension — BP4")''')

md("48c89535", r'''### 1.6 `dim_status_implementasi_ki` — Status Implementasi KI _(Local — BP4)_

Setiap status DJKI diberi kode untuk mengelompokkan catatan KI.''')

code("e458341b", r'''# dim_status_implementasi_ki
# Sumber: statis — status yang ada di data KI + status aplikasi/komersialisasi
# Grain  : 1 baris = 1 status unik
dim_status_implementasi_ki = pd.DataFrame([
    {"id_status_implementasi": 1, "kode_status": "SELESAI",
     "nama_status": "Sertifikat Selesai",
     "deskripsi"  : "KI telah mendapatkan sertifikat resmi dari DJKI"},
    {"id_status_implementasi": 2, "kode_status": "PENGAJUAN",
     "nama_status": "Pengajuan DJKI",
     "deskripsi"  : "KI sedang dalam proses pengajuan ke DJKI"},
    {"id_status_implementasi": 3, "kode_status": "APL_Y",
     "nama_status": "Sudah Diaplikasikan",
     "deskripsi"  : "KI telah diimplementasikan pada mitra/industri"},
    {"id_status_implementasi": 4, "kode_status": "APL_N",
     "nama_status": "Belum Diaplikasikan",
     "deskripsi"  : "KI belum diimplementasikan"},
    {"id_status_implementasi": 5, "kode_status": "KOM_Y",
     "nama_status": "Sudah Dikomersialisasikan",
     "deskripsi"  : "KI telah menghasilkan nilai ekonomi"},
    {"id_status_implementasi": 6, "kode_status": "KOM_N",
     "nama_status": "Belum Dikomersialisasikan",
     "deskripsi"  : "KI belum menghasilkan nilai ekonomi"},
])

tampilkan_tabel(dim_status_implementasi_ki, "Dimensi status implementasi KI")''')

md("33fee71f", r'''Tabel `dim_status_implementasi_ki` disimpan dalam format CSV dan Excel.''')

code("d34b8e39", r'''# Simpan dim_status_implementasi_ki
save_csv(dim_status_implementasi_ki, DIM_DIR, "dim_status_implementasi_ki.csv")
save_excel_single(dim_status_implementasi_ki, XL_DIR,
                  "dim_status_implementasi_ki.xlsx",
                  sheet_name="dim_status_impl_ki",
                  header_color=THEME["dim_local"],
                  table_type="Local Dimension — BP4")''')

md("ffd7dd11", r'''### 1.7 `dim_tim_startup` — Dimensi Tim Startup _(Local — BP5)_

Data startup dan peserta inkubasi digunakan untuk menyusun identitas tim.''')

code("c25bc486", r'''# dim_tim_startup
# Sumber: df_st (nama startup, batch, deskripsi) + df_ink (prodi mayoritas)
# Grain  : 1 baris = 1 tim startup unik
# Hitung prodi mayoritas per startup dari data inkubasi
prodi_mayoritas = (
    df_ink.groupby("nama_startup")["prodi"]
    .agg(lambda x: x.value_counts().index[0] if len(x) > 0 else None)
    .reset_index()
    .rename(columns={"prodi": "prodi_mayoritas"})
)

# Inferensi bidang usaha dari deskripsi
# Kelompokkan bidang usaha berdasarkan kata kunci dalam deskripsi.
def infer_bidang_usaha(deskripsi: str) -> str:
    d = str(deskripsi).lower()
    if any(k in d for k in ["ai", "artificial intelligence", "machine learning",
                             "data", "algoritma"]):
        return "Teknologi & AI"
    elif any(k in d for k in ["kesehatan", "klinik", "medis", "health", "dokter"]):
        return "Kesehatan (HealthTech)"
    elif any(k in d for k in ["edukasi", "pendidikan", "belajar", "sekolah",
                              "mahasiswa", "pembelajaran"]):
        return "Pendidikan (EduTech)"
    elif any(k in d for k in ["makanan", "minuman", "food", "kopi", "juice",
                              "meal", "coffee"]):
        return "Food & Beverage"
    elif any(k in d for k in ["pertanian", "sawit", "farm", "agri", "tanam"]):
        return "Agrikultur (AgriTech)"
    elif any(k in d for k in ["lingkungan", "sampah", "energi", "solar", "iot"]):
        return "Lingkungan & IoT"
    elif any(k in d for k in ["disabilitas", "inklusif", "sosial", "ketenagakerjaan"]):
        return "Sosial & Inklusi"
    elif any(k in d for k in ["platform", "marketplace", "aplikasi", "mobile", "web"]):
        return "Platform Digital"
    return "Lainnya"

# Gabung startup + prodi mayoritas
dim_tim_startup = df_st[["nama_startup", "batch", "tahun", "deskripsi"]].copy()
dim_tim_startup = dim_tim_startup.merge(prodi_mayoritas, on="nama_startup", how="left")
dim_tim_startup["bidang_usaha"]    = dim_tim_startup["deskripsi"].apply(infer_bidang_usaha)
dim_tim_startup["batch_pembinaan"] = dim_tim_startup["batch"].apply(
    lambda x: f"Batch {int(x)}" if pd.notna(x) else "Pre-Batch"
)
dim_tim_startup = dim_tim_startup.rename(columns={
    "nama_startup" : "nama_tim",
    "tahun"        : "tahun_terdaftar",
})
dim_tim_startup.insert(0, "id_tim_startup", range(1, len(dim_tim_startup) + 1))
dim_tim_startup = dim_tim_startup[[
    "id_tim_startup", "nama_tim", "bidang_usaha",
    "batch_pembinaan", "tahun_terdaftar", "prodi_mayoritas"
]]

tampilkan_tabel(dim_tim_startup.head(10), "Dimensi tim startup (10 baris)")
print(f"Ukuran tabel: {len(dim_tim_startup)} baris dan {len(dim_tim_startup.columns)} kolom.")
tampilkan_tabel(dim_tim_startup["bidang_usaha"].value_counts().rename_axis("bidang_usaha").reset_index(name="Jumlah baris"),
                "Distribusi bidang usaha")''')

md("9a731347", r'''Tabel `dim_tim_startup` disimpan dalam format CSV dan Excel.''')

code("c6043508", r'''# Simpan dim_tim_startup
save_csv(dim_tim_startup, DIM_DIR, "dim_tim_startup.csv")
save_excel_single(dim_tim_startup, XL_DIR, "dim_tim_startup.xlsx",
                  sheet_name="dim_tim_startup",
                  header_color=THEME["dim_local"],
                  table_type="Local Dimension — BP5")''')

md("8a1e347f", r'''### 1.8 `dim_status_pendanaan` — Status Pendanaan/Inkubasi _(Local — BP5)_

Kode status membedakan kelompok pembinaan dan pendanaan startup.''')

code("d1b4b91e", r'''# dim_status_pendanaan
# Sumber: statis — status pendanaan/inkubasi startup
# Grain  : 1 baris = 1 status pendanaan unik
dim_status_pendanaan = pd.DataFrame([
    {"id_status_pendanaan": 1, "kode_status": "INKUBASI_AKTIF",
     "nama_status": "Aktif Inkubasi",
     "deskripsi"  : "Startup sedang aktif mengikuti program inkubasi FIF"},
    {"id_status_pendanaan": 2, "kode_status": "INKUBASI_SELESAI",
     "nama_status": "Selesai Inkubasi",
     "deskripsi"  : "Startup telah menyelesaikan program inkubasi"},
    {"id_status_pendanaan": 3, "kode_status": "MANDIRI",
     "nama_status": "Mandiri (Pre-Batch)",
     "deskripsi"  : "Startup terdaftar sebelum sistem batch, status mandiri"},
    {"id_status_pendanaan": 4, "kode_status": "BATCH_22",
     "nama_status": "Batch 22 (2025)",
     "deskripsi"  : "Startup dalam gelombang Batch 22 tahun 2025"},
    {"id_status_pendanaan": 5, "kode_status": "BATCH_23",
     "nama_status": "Batch 23 (2026)",
     "deskripsi"  : "Startup dalam gelombang Batch 23 tahun 2026"},
    {"id_status_pendanaan": 6, "kode_status": "BATCH_24",
     "nama_status": "Batch 24 (2026)",
     "deskripsi"  : "Startup dalam gelombang Batch 24 tahun 2026"},
])

tampilkan_tabel(dim_status_pendanaan, "Dimensi status pendanaan")''')

md("db05afc1", r'''Tabel `dim_status_pendanaan` disimpan dalam format CSV dan Excel.''')

code("a711fef3", r'''# Simpan dim_status_pendanaan
save_csv(dim_status_pendanaan, DIM_DIR, "dim_status_pendanaan.csv")
save_excel_single(dim_status_pendanaan, XL_DIR, "dim_status_pendanaan.xlsx",
                  sheet_name="dim_status_pendanaan",
                  header_color=THEME["dim_local"],
                  table_type="Local Dimension — BP5")''')

md("712e0cb6", r'''### 1.9 `dim_jenis_kegiatan` — Dimensi Jenis Kegiatan _(Local — BP3)_

Kode kegiatan mengelompokkan catatan penelitian dan pengabdian kepada masyarakat.''')

code("f28f70a3", r'''# dim_jenis_kegiatan
# Sumber: statis — kategori kegiatan penelitian & PKM
# Grain  : 1 baris = 1 jenis kegiatan
dim_jenis_kegiatan = pd.DataFrame([
    {"id_jenis_kegiatan": 1,  "kode_jenis": "PKM-RE",
     "nama_jenis": "PKM Riset Eksakta"},
    {"id_jenis_kegiatan": 2,  "kode_jenis": "PKM-RSH",
     "nama_jenis": "PKM Riset Sosial Humaniora"},
    {"id_jenis_kegiatan": 3,  "kode_jenis": "PKM-K",
     "nama_jenis": "PKM Kewirausahaan"},
    {"id_jenis_kegiatan": 4,  "kode_jenis": "PKM-PM",
     "nama_jenis": "PKM Pengabdian Masyarakat"},
    {"id_jenis_kegiatan": 5,  "kode_jenis": "PKM-PI",
     "nama_jenis": "PKM Penerapan Iptek"},
    {"id_jenis_kegiatan": 6,  "kode_jenis": "PKM-KC",
     "nama_jenis": "PKM Karsa Cipta"},
    {"id_jenis_kegiatan": 7,  "kode_jenis": "RISET-INT",
     "nama_jenis": "Penelitian Internal (DRTPM)"},
    {"id_jenis_kegiatan": 8,  "kode_jenis": "RISET-EKS",
     "nama_jenis": "Penelitian Eksternal / Hibah"},
    {"id_jenis_kegiatan": 9,  "kode_jenis": "INKUBASI",
     "nama_jenis": "Program Inkubasi Startup"},
    {"id_jenis_kegiatan": 10, "kode_jenis": "KOMPETISI",
     "nama_jenis": "Kompetisi Inovasi"},
])

tampilkan_tabel(dim_jenis_kegiatan, "Dimensi jenis kegiatan")''')

md("b8893393", r'''Tabel `dim_jenis_kegiatan` disimpan dalam format CSV dan Excel.''')

code("d47d8b13", r'''# Simpan dim_jenis_kegiatan
save_csv(dim_jenis_kegiatan, DIM_DIR, "dim_jenis_kegiatan.csv")
save_excel_single(dim_jenis_kegiatan, XL_DIR, "dim_jenis_kegiatan.xlsx",
                  sheet_name="dim_jenis_kegiatan",
                  header_color=THEME["dim_local"],
                  table_type="Local Dimension — BP3")''')

md("83cb28d8", r'''### 1.10 Ringkasan Semua Dimensi

Jumlah baris dan kolom dirangkum untuk sembilan tabel dimensi.''')

code("8ef1d71e", r'''all_dims = [
    (dim_waktu,                  "Conformed"),
    (dim_inovasi,                "Conformed"),
    (dim_program_studi,          "Conformed"),
    (dim_mitra,                  "Conformed"),
    (dim_jenis_ki,               "Local BP4"),
    (dim_status_implementasi_ki, "Local BP4"),
    (dim_tim_startup,            "Local BP5"),
    (dim_status_pendanaan,       "Local BP5"),
    (dim_jenis_kegiatan,         "Local BP3"),
]

dim_names = [
    "dim_waktu", "dim_inovasi", "dim_program_studi", "dim_mitra",
    "dim_jenis_ki", "dim_status_implementasi_ki",
    "dim_tim_startup", "dim_status_pendanaan", "dim_jenis_kegiatan",
]

ringkasan = pd.DataFrame(
    [(name, tipe, len(df), len(df.columns)) for name, (df, tipe) in zip(dim_names, all_dims)],
    columns=["Nama tabel", "Jenis", "Jumlah baris", "Jumlah kolom"],
)
tampilkan_tabel(ringkasan, "Ringkasan tabel dimensi")''')

md("f7bb579e", r'''## 2. Tabel fakta

Setiap tabel menyimpan ukuran pada tingkat rincian sesuai proses bisnisnya.

| Tabel fakta | Proses bisnis | Jenis fakta |
|---|---|---|
| `fact_kekayaan_intelektual` | BP4 | Accumulating Snapshot |
| `fact_status_startup` | BP5 | Periodic Snapshot |
| `fact_kolaborasi_industri` | BP1 | Transaction |
| `fact_penelitian_pkm` | BP3 | Transaction |
''')

md("2d0941db", r'''### 2.0 Pemetaan kunci dimensi

Pemetaan nilai sumber ke kunci dimensi digunakan saat menyusun tabel fakta.''')

code("7a89a6c3", r'''# Lookup dict untuk resolve FK
# Mapping dari nilai natural key → surrogate key

# dim_waktu: (tahun, semester) → id_waktu
waktu_lookup = {
    (row["tahun"], row["semester"]): row["id_waktu"]
    for _, row in dim_waktu.iterrows()
}

# dim_inovasi: id_KI asli (kolom 'no') → id_inovasi
inovasi_lookup = dict(zip(dim_inovasi["id_inovasi"], dim_inovasi["id_inovasi"]))
# (id_inovasi = id asli dari KI, sudah sama)

# dim_jenis_ki: nama kategori → id_jenis_ki
jenis_ki_lookup = dict(zip(dim_jenis_ki["nama_jenis_ki"], dim_jenis_ki["id_jenis_ki"]))

# dim_status_implementasi_ki: nama_status → id_status
status_ki_lookup = dict(zip(
    dim_status_implementasi_ki["nama_status"],
    dim_status_implementasi_ki["id_status_implementasi"]
))

# dim_mitra: nama_mitra → id_mitra
mitra_lookup = dict(zip(dim_mitra["nama_mitra"], dim_mitra["id_mitra"]))

# dim_tim_startup: nama_tim → id_tim_startup
tim_lookup = dict(zip(dim_tim_startup["nama_tim"], dim_tim_startup["id_tim_startup"]))

# dim_status_pendanaan: batch + tahun → id_status_pendanaan
# Petakan tahun dan batch pembinaan ke kunci status pendanaan.
def resolve_status_pendanaan(batch, tahun) -> int:
    if pd.isna(batch):
        return 3   # MANDIRI
    b = int(batch)
    if b == 22:  return 4
    elif b == 23: return 5
    elif b == 24: return 6
    return 3

# dim_program_studi: (prodi, kampus) → id_program_studi
prodi_lookup = {
    (row["nama_prodi"], row["kampus"]): row["id_program_studi"]
    for _, row in dim_program_studi.iterrows()
}

pemetaan = {"Waktu": waktu_lookup, "Jenis KI": jenis_ki_lookup, "Mitra": mitra_lookup,
            "Tim startup": tim_lookup, "Program studi": prodi_lookup}
tampilkan_tabel(pd.DataFrame([(nama, len(kunci)) for nama, kunci in pemetaan.items()],
                             columns=["Dimensi", "Jumlah entri"]), "Pemetaan kunci dimensi")''')

md("5c58c1c5", r'''### 2.1 `fact_kekayaan_intelektual` — Accumulating Snapshot _(BP4)_

Setiap baris mewakili satu karya KI beserta status implementasinya. Kolom `jumlah_ki` bernilai satu agar karya dapat dijumlahkan per kategori atau status.''')

code("3b5ea2dc", r'''# fact_kekayaan_intelektual
# Sumber: df_ki (semua baris)
# Kolom FK: id_waktu_pendaftaran, id_waktu_implementasi, id_jenis_ki,
#            id_status_implementasi, id_inovasi (opsional), id_mitra (opsional)
# Measure : jumlah_ki, indikator_terimplementasi, selang_waktu_impl_hari
rows_fact_ki = []

# Waktu default: semua data KI diasumsikan dari periode Des 2025 – Jul 2026
# (berdasarkan nama file: Data_KI_FIF_Des25-Jul26)
# Semester Ganjil 2025 = id_waktu 1 (tahun=2025, semester=Ganjil)
DEFAULT_WAKTU_ID = waktu_lookup.get((2025, "Ganjil"), 1)

for _, row in df_ki.iterrows():
    # FK — jenis KI
    id_jenis = jenis_ki_lookup.get(row["kategori"], None)

    # FK — status implementasi (dari kolom 'status' = Sertifikat/Pengajuan)
    status_map = {
        "Sertifikat Selesai": status_ki_lookup.get("Sertifikat Selesai", 1),
        "Pengajuan DJKI"    : status_ki_lookup.get("Pengajuan DJKI", 2),
    }
    id_status_impl = status_map.get(str(row["status"]), None)

    # FK — mitra (dari objek_pengaplikasian) — opsional
    objek_apl = row.get("objek_pengaplikasian")
    id_mitra_fk = mitra_lookup.get(str(objek_apl), None) if pd.notna(objek_apl) else None

    # Ukuran: indikator_terimplementasi (1 jika sudah aplikasi DAN komersialisasi)
    apl = row["sudah_di_aplikasikan"]
    kom = row["sudah_di_komersialisasikan"]

    if apl is True and kom is True:
        indikator = "Implementasi Penuh"
    elif apl is True:
        indikator = "Diaplikasikan (belum komersialisasi)"
    elif kom is True:
        indikator = "Dikomersialisasikan (belum diaplikasikan)"
    else:
        indikator = "Belum Terimplementasi"

    rows_fact_ki.append({
        "id_waktu_pendaftaran"     : DEFAULT_WAKTU_ID,
        "id_waktu_implementasi"    : DEFAULT_WAKTU_ID if (apl or kom) else None,
        "id_jenis_ki"              : id_jenis,
        "id_status_implementasi"   : id_status_impl,
        "id_inovasi"               : int(row["no"]),
        "id_mitra"                 : id_mitra_fk,
        "jumlah_ki"                : 1,
        "indikator_terimplementasi": indikator,
        "selang_waktu_impl_hari"   : None,  # tidak tersedia di data sumber
        "flag_aplikasi_tanpa_objek": bool(row["flag_aplikasi_tanpa_objek"]),
    })

fact_ki = pd.DataFrame(rows_fact_ki)
fact_ki.insert(0, "id_fakta_ki", range(1, len(fact_ki) + 1))

tampilkan_tabel(fact_ki.head(5), "Fakta kekayaan intelektual (5 baris)")
print(f"Ukuran tabel: {len(fact_ki)} baris dan {len(fact_ki.columns)} kolom.")
tampilkan_tabel(fact_ki["indikator_terimplementasi"].value_counts().rename_axis("indikator_terimplementasi").reset_index(name="Jumlah baris"),
                "Distribusi indikator terimplementasi")
print(f"\nNull id_mitra (KI belum diaplikasikan): {fact_ki['id_mitra'].isna().sum()}")''')

md("b97e6f23", r'''Tabel `fact_kekayaan_intelektual` disimpan dalam format CSV dan Excel.''')

code("ada4d46a", r'''# Simpan fact_kekayaan_intelektual
save_csv(fact_ki, FACT_DIR, "fact_kekayaan_intelektual.csv")
save_excel_single(fact_ki, XL_DIR, "fact_kekayaan_intelektual.xlsx",
                  sheet_name="fact_ki",
                  header_color=THEME["fact"],
                  table_type="Accumulating Snapshot — BP4")''')

md("a1bacc05", r'''### 2.2 `fact_status_startup` — Periodic Snapshot _(BP5)_

Setiap baris mewakili satu peserta dalam satu periode inkubasi. Ukuran tim dan penanda NIM duplikat disertakan pada catatan peserta.''')

code("f2442a1d", r'''# fact_status_startup
# Sumber: df_ink (peserta inkubasi) + df_st (data startup master)
# Grain  : 1 baris = 1 peserta × 1 periode inkubasi
# FK     : id_waktu_periode, id_tim_startup, id_status_pendanaan, id_program_studi
# Ukuran: jumlah_tim (denormalized per startup), is_nim_duplikat
# Hitung jumlah anggota per startup
tim_size = df_ink.groupby("nama_startup").size().rename("jumlah_tim").reset_index()

# Periode inkubasi: Ganjil 2025 (berdasarkan data)
PERIODE_INKUBASI = waktu_lookup.get((2025, "Ganjil"), 1)

rows_fact_st = []
for _, row in df_ink.iterrows():
    # FK — tim startup
    id_tim = tim_lookup.get(row["nama_startup"], None)

    # FK — status pendanaan (dari data startup master)
    startup_row = df_st[df_st["nama_startup"] == row["nama_startup"]]
    if len(startup_row) > 0:
        batch_val = startup_row.iloc[0]["batch"]
        tahun_val = startup_row.iloc[0]["tahun"]
        id_status_pendanaan = resolve_status_pendanaan(batch_val, tahun_val)
    else:
        id_status_pendanaan = 1   # INKUBASI_AKTIF default

    # FK — program studi
    id_prodi = prodi_lookup.get((row["prodi"], row["universitas"]), None)

    # Measure — jumlah tim dari lookup
    j_tim = tim_size[tim_size["nama_startup"] == row["nama_startup"]]["jumlah_tim"].values
    jumlah_tim_val = int(j_tim[0]) if len(j_tim) > 0 else 1

    rows_fact_st.append({
        "id_waktu_periode"   : PERIODE_INKUBASI,
        "id_tim_startup"     : id_tim,
        "id_status_pendanaan": id_status_pendanaan,
        "id_program_studi"   : id_prodi,
        "nama_peserta"       : row["nama"],
        "nim_peserta"        : row["nim"],
        "jumlah_tim"         : jumlah_tim_val,
        "is_nim_duplikat"    : bool(row["flag_nim_duplikat"]),
    })

fact_startup = pd.DataFrame(rows_fact_st)
fact_startup.insert(0, "id_fakta_startup", range(1, len(fact_startup) + 1))

tampilkan_tabel(fact_startup.head(5), "Fakta status startup (5 baris)")
print(f"Ukuran tabel: {len(fact_startup)} baris dan {len(fact_startup.columns)} kolom.")
print(f"\nNIM duplikat: {fact_startup['is_nim_duplikat'].sum()} baris")
tampilkan_tabel(fact_startup["id_status_pendanaan"].value_counts().rename_axis("id_status_pendanaan").reset_index(name="Jumlah baris"),
                "Distribusi id status pendanaan")''')

md("698910d4", r'''Tabel `fact_status_startup` disimpan dalam format CSV dan Excel.''')

code("6fabe59e", r'''# Simpan fact_status_startup
save_csv(fact_startup, FACT_DIR, "fact_status_startup.csv")
save_excel_single(fact_startup, XL_DIR, "fact_status_startup.xlsx",
                  sheet_name="fact_startup",
                  header_color=THEME["fact"],
                  table_type="Periodic Snapshot — BP5")''')

md("cdfe89bb", r'''### 2.3 `fact_kolaborasi_industri` — Transaction Fact _(BP1)_

Setiap baris mencatat kolaborasi berdasarkan karya KI yang sudah diaplikasikan dan memiliki keterangan mitra.''')

code("748fd3bf", r'''# fact_kolaborasi_industri
# Sumber: df_ki yang sudah_di_aplikasikan = True
# Grain  : 1 baris = 1 kolaborasi (1 KI × 1 mitra)
# FK     : id_waktu_mulai, id_mitra, id_inovasi, id_program_studi
# Ukuran: jumlah_kolaborasi (=1), indikator_terkomersialisasi
# Ambil KI yang sudah diaplikasikan & memiliki data mitra
ki_applied = df_ki[
    (df_ki["sudah_di_aplikasikan"] == True) &
    (df_ki["objek_pengaplikasian"].notna())
].copy()

rows_kolab = []
for _, row in ki_applied.iterrows():
    objek = str(row["objek_pengaplikasian"])
    id_mitra_fk = mitra_lookup.get(objek, None)

    # Prodi kontributor — tidak langsung tersedia, default None
    id_prodi_fk = None

    rows_kolab.append({
        "id_waktu_mulai"            : waktu_lookup.get((2025, "Ganjil"), 1),
        "id_mitra"                  : id_mitra_fk,
        "id_inovasi"                : int(row["no"]),
        "id_program_studi"          : id_prodi_fk,
        "jumlah_kolaborasi"         : 1,
        "indikator_terkomersialisasi": bool(row["sudah_di_komersialisasikan"])
                                       if pd.notna(row["sudah_di_komersialisasikan"])
                                       else False,
        "nama_kontributor"          : row["nama"],
        "nama_mitra_text"           : objek,
    })

fact_kolab = pd.DataFrame(rows_kolab)
fact_kolab.insert(0, "id_fakta_kolaborasi", range(1, len(fact_kolab) + 1))

tampilkan_tabel(fact_kolab, "Fakta kolaborasi industri")
print(f"Ukuran tabel: {len(fact_kolab)} baris dan {len(fact_kolab.columns)} kolom.")
print(f"\nKolaborasi terkomersialisasi: {fact_kolab['indikator_terkomersialisasi'].sum()}")''')

md("d5e047c6", r'''Tabel `fact_kolaborasi_industri` disimpan dalam format CSV dan Excel.''')

code("01b6ecc0", r'''# Simpan fact_kolaborasi_industri
save_csv(fact_kolab, FACT_DIR, "fact_kolaborasi_industri.csv")
save_excel_single(fact_kolab, XL_DIR, "fact_kolaborasi_industri.xlsx",
                  sheet_name="fact_kolaborasi",
                  header_color=THEME["fact"],
                  table_type="Transaction Fact — BP1")''')

md("1670d92a", r'''### 2.4 `fact_penelitian_pkm` — Transaction Fact _(BP3)_

Setiap baris mewakili kegiatan yang dikaitkan dengan satu startup. Jenis kegiatan dan jumlah pelaksana digunakan untuk merangkum keterlibatan mahasiswa.''')

code("84da1fba", r'''# fact_penelitian_pkm
# Sumber: df_st (semua startup = representasi kegiatan PKM-K / inkubasi)
# Grain  : 1 baris = 1 startup × 1 jenis kegiatan (PKM-K atau INKUBASI)
# FK     : id_waktu, id_program_studi, id_jenis_kegiatan, id_inovasi (opsional)
# Ukuran: jumlah_kegiatan (=1), indikator_bermuara_startup,
#           jumlah_pelaksana_mahasiswa
# Jumlah mahasiswa per startup dari inkubasi
anggota_per_startup = (
    df_ink.groupby("nama_startup")
    .agg(
        jumlah_mahasiswa=("nim", "count"),
        prodi_pertama=("prodi", "first"),
        kampus_pertama=("universitas", "first"),
    )
    .reset_index()
)

# Jenis kegiatan: semua startup dikategorikan sebagai PKM-K atau INKUBASI
PKM_K_ID   = 3   # PKM Kewirausahaan
INKUBASI_ID = 9  # Program Inkubasi

rows_pkm = []
for _, row in df_st.iterrows():
    # Ambil data prodi dari inkubasi (jika ada)
    info = anggota_per_startup[anggota_per_startup["nama_startup"] == row["nama_startup"]]
    if len(info) > 0:
        prodi_val  = info.iloc[0]["prodi_pertama"]
        kampus_val = info.iloc[0]["kampus_pertama"]
        jml_mhs    = int(info.iloc[0]["jumlah_mahasiswa"])
        id_jenis   = INKUBASI_ID
        bermuara   = True   # startup ini sudah ada di program inkubasi
    else:
        prodi_val  = None
        kampus_val = None
        jml_mhs    = 0
        id_jenis   = PKM_K_ID
        bermuara   = False   # startup tidak ada di data inkubasi

    id_prodi_fk = prodi_lookup.get((prodi_val, kampus_val), None) if prodi_val else None
    id_tim_fk   = tim_lookup.get(row["nama_startup"], None)

    # Waktu: sesuai tahun startup
    semester = "Ganjil"
    id_waktu_fk = waktu_lookup.get((int(row["tahun"]), semester),
                                    waktu_lookup.get((2025, "Ganjil"), 1))

    rows_pkm.append({
        "id_waktu"                       : id_waktu_fk,
        "id_program_studi"               : id_prodi_fk,
        "id_jenis_kegiatan"              : id_jenis,
        "id_inovasi"                     : None,     # PKM tidak terikat 1 KI spesifik
        "id_tim_startup"                 : id_tim_fk,
        "jumlah_kegiatan"                : 1,
        "indikator_bermuara_startup"     : bermuara,
        "jumlah_pelaksana_mahasiswa"     : jml_mhs,
        "jumlah_pelaksana_dosen"         : None,     # tidak ada di data
        "nama_startup"                   : row["nama_startup"],
    })

fact_pkm = pd.DataFrame(rows_pkm)
fact_pkm.insert(0, "id_fakta_penelitian", range(1, len(fact_pkm) + 1))

tampilkan_tabel(fact_pkm.head(8), "Fakta penelitian dan PkM (8 baris pertama)")
print(f"Ukuran tabel: {len(fact_pkm)} baris dan {len(fact_pkm.columns)} kolom.")
print(f"\nBermuara startup: {fact_pkm['indikator_bermuara_startup'].sum()} / {len(fact_pkm)}")
print(f"Rata-rata mahasiswa per kegiatan: {fact_pkm['jumlah_pelaksana_mahasiswa'].mean():.1f}")''')

md("e2574d57", r'''Tabel `fact_penelitian_pkm` disimpan dalam format CSV dan Excel.''')

code("2effe0e2", r'''# Simpan fact_penelitian_pkm
save_csv(fact_pkm, FACT_DIR, "fact_penelitian_pkm.csv")
save_excel_single(fact_pkm, XL_DIR, "fact_penelitian_pkm.xlsx",
                  sheet_name="fact_pkm",
                  header_color=THEME["fact"],
                  table_type="Transaction Fact — BP3")''')

md("08653551", r'''### 2.5 Ringkasan tabel fakta

Jumlah baris dan kolom dirangkum untuk empat tabel fakta.''')

code("6f2e33ea", r'''all_facts = [
    ("fact_kekayaan_intelektual", fact_ki,     "Accumulating — BP4"),
    ("fact_status_startup",       fact_startup, "Periodic Snap — BP5"),
    ("fact_kolaborasi_industri",  fact_kolab,   "Transaction — BP1"),
    ("fact_penelitian_pkm",       fact_pkm,     "Transaction — BP3"),
]

ringkasan = pd.DataFrame(
    [(name, tipe, len(df), len(df.columns)) for name, df, tipe in all_facts],
    columns=["Nama tabel", "Jenis", "Jumlah baris", "Jumlah kolom"],
)
tampilkan_tabel(ringkasan, "Ringkasan tabel fakta")''')

md("0fe7c392", r'''## 3. Validasi kunci asing

Setiap kunci asing yang terisi harus merujuk pada baris dimensi. Kunci yang wajib terisi juga diperiksa terhadap nilai kosong.''')

code("a1eb06ae", r'''# Fungsi validasi FK
# Periksa kesesuaian kunci asing dengan kunci pada dimensi tujuan.
def check_fk(fact_df, fk_col, dim_df, pk_col, fact_name, dim_name,
             allow_null=True):
    """
    Cek apakah FK di fact_df (fk_col) semuanya ada di dim_df (pk_col).
    Null FK hanya diterima jika allow_null=True.
    """
    keys = fact_df[fk_col]
    invalid = keys.notna() & ~keys.isin(dim_df[pk_col])
    if invalid.any() or (not allow_null and keys.isna().any()):
        raise ValueError(f"Kunci asing tidak valid pada {fact_name}.{fk_col} terhadap {dim_name}.{pk_col}")


check_fk(fact_ki, "id_waktu_pendaftaran",    dim_waktu, "id_waktu",
         "fact_ki", "dim_waktu", allow_null=False)
check_fk(fact_ki, "id_jenis_ki",             dim_jenis_ki, "id_jenis_ki",
         "fact_ki", "dim_jenis_ki")
check_fk(fact_ki, "id_status_implementasi",  dim_status_implementasi_ki, "id_status_implementasi",
         "fact_ki", "dim_status_ki")
check_fk(fact_ki, "id_inovasi",              dim_inovasi, "id_inovasi",
         "fact_ki", "dim_inovasi", allow_null=False)
check_fk(fact_ki, "id_mitra",               dim_mitra, "id_mitra",
         "fact_ki", "dim_mitra", allow_null=True)

check_fk(fact_startup, "id_waktu_periode",    dim_waktu, "id_waktu",
         "fact_startup", "dim_waktu", allow_null=False)
check_fk(fact_startup, "id_tim_startup",      dim_tim_startup, "id_tim_startup",
         "fact_startup", "dim_tim", allow_null=True)
check_fk(fact_startup, "id_status_pendanaan", dim_status_pendanaan, "id_status_pendanaan",
         "fact_startup", "dim_status_pend", allow_null=False)
check_fk(fact_startup, "id_program_studi",    dim_program_studi, "id_program_studi",
         "fact_startup", "dim_prodi", allow_null=True)

check_fk(fact_kolab, "id_waktu_mulai", dim_waktu, "id_waktu",
         "fact_kolab", "dim_waktu", allow_null=False)
check_fk(fact_kolab, "id_mitra",       dim_mitra, "id_mitra",
         "fact_kolab", "dim_mitra", allow_null=True)
check_fk(fact_kolab, "id_inovasi",     dim_inovasi, "id_inovasi",
         "fact_kolab", "dim_inovasi", allow_null=False)

check_fk(fact_pkm, "id_waktu",         dim_waktu, "id_waktu",
         "fact_pkm", "dim_waktu", allow_null=False)
check_fk(fact_pkm, "id_program_studi", dim_program_studi, "id_program_studi",
         "fact_pkm", "dim_prodi", allow_null=True)
check_fk(fact_pkm, "id_jenis_kegiatan",dim_jenis_kegiatan, "id_jenis_kegiatan",
         "fact_pkm", "dim_jenis_keg", allow_null=False)
check_fk(fact_pkm, "id_tim_startup",   dim_tim_startup, "id_tim_startup",
         "fact_pkm", "dim_tim", allow_null=True)

print("Seluruh kunci asing yang diperiksa sesuai dengan tabel dimensi.")''')

md("52e59545", r'''## 4. Ekspor buku kerja gabungan

Lembar indeks mencatat nama, ukuran, dan deskripsi sembilan tabel dimensi serta empat tabel fakta.''')

code("ca44f176", r'''# Buat workbook master
wb_master = openpyxl.Workbook()

# Hapus sheet default kosong
wb_master.remove(wb_master.active)

# INDEX SHEET
ws_idx = wb_master.create_sheet("INDEX", 0)
ws_idx.column_dimensions["A"].width = 35
ws_idx.column_dimensions["B"].width = 25
ws_idx.column_dimensions["C"].width = 10
ws_idx.column_dimensions["D"].width = 10
ws_idx.column_dimensions["E"].width = 55

idx_header = ["Nama Tabel", "Tipe", "Baris", "Kolom", "Deskripsi"]
ws_idx.append(idx_header)
for cell in ws_idx[1]:
    cell.fill = PatternFill("solid", fgColor="2C3E50")
    cell.font = Font(bold=True, color="FFFFFF", size=11)
    cell.alignment = Alignment(horizontal="center")

idx_data = [
    # Dimensi Conformed
    ("dim_waktu",                "Conformed Dim",    len(dim_waktu),
     len(dim_waktu.columns),     "Dimensi waktu akademik (semester, tahun)"),
    ("dim_inovasi",              "Conformed Dim",    len(dim_inovasi),
     len(dim_inovasi.columns),   "Dimensi inovasi / kekayaan intelektual"),
    ("dim_program_studi",        "Conformed Dim",    len(dim_program_studi),
     len(dim_program_studi.columns), "Dimensi program studi + kampus"),
    ("dim_mitra",                "Conformed Dim",    len(dim_mitra),
     len(dim_mitra.columns),     "Dimensi mitra industri / institusi"),
    # Dimensi Local
    ("dim_jenis_ki",             "Local Dim BP4",    len(dim_jenis_ki),
     len(dim_jenis_ki.columns),  "Jenis KI (Hak Cipta, Paten, dll)"),
    ("dim_status_impl_ki",       "Local Dim BP4",    len(dim_status_implementasi_ki),
     len(dim_status_implementasi_ki.columns), "Status implementasi KI"),
    ("dim_tim_startup",          "Local Dim BP5",    len(dim_tim_startup),
     len(dim_tim_startup.columns), "Identitas tim startup"),
    ("dim_status_pendanaan",     "Local Dim BP5",    len(dim_status_pendanaan),
     len(dim_status_pendanaan.columns), "Status pendanaan / batch inkubasi"),
    ("dim_jenis_kegiatan",       "Local Dim BP3",    len(dim_jenis_kegiatan),
     len(dim_jenis_kegiatan.columns), "Kategori kegiatan (PKM, Penelitian, dll)"),
    # Tabel fakta
    ("fact_kekayaan_intelektual","Fact BP4",         len(fact_ki),
     len(fact_ki.columns),       "KI accumulating snapshot — status aplikasi & komersialisasi"),
    ("fact_status_startup",      "Fact BP5",         len(fact_startup),
     len(fact_startup.columns),  "Peserta inkubasi periodic snapshot"),
    ("fact_kolaborasi_industri", "Fact BP1",         len(fact_kolab),
     len(fact_kolab.columns),    "Kolaborasi KI dengan mitra industri"),
    ("fact_penelitian_pkm",      "Fact BP3",         len(fact_pkm),
     len(fact_pkm.columns),      "Kegiatan PKM / penelitian per startup"),
]

tipe_color = {
    "Conformed Dim": "FFF3E0",
    "Local Dim BP3": "E8F5E9",
    "Local Dim BP4": "E8F5E9",
    "Local Dim BP5": "E8F5E9",
    "Fact BP1": "E3F2FD",
    "Fact BP3": "E3F2FD",
    "Fact BP4": "E3F2FD",
    "Fact BP5": "E3F2FD",
}

for row_data in idx_data:
    ws_idx.append(list(row_data))
    tipe = row_data[1]
    color = tipe_color.get(tipe, "FFFFFF")
    for cell in ws_idx[ws_idx.max_row]:
        cell.fill = PatternFill("solid", fgColor=color)
        cell.alignment = Alignment(vertical="center")
        cell.border = BORDER_THIN

ws_idx.freeze_panes = "A2"''')

md("10d2e09b", r'''Setiap tabel ditulis pada lembar tersendiri sebelum buku kerja disimpan.''')

code("0c3eba68", r'''# Tambahkan semua sheet dimensi & fakta
sheets_to_add = [
    # (DataFrame, nama_sheet, warna_header)
    (dim_waktu,                  "dim_waktu",          THEME["dim_conformed"]),
    (dim_inovasi,                "dim_inovasi",         THEME["dim_conformed"]),
    (dim_program_studi,          "dim_program_studi",   THEME["dim_conformed"]),
    (dim_mitra,                  "dim_mitra",           THEME["dim_conformed"]),
    (dim_jenis_ki,               "dim_jenis_ki",        THEME["dim_local"]),
    (dim_status_implementasi_ki, "dim_status_impl_ki",  THEME["dim_local"]),
    (dim_tim_startup,            "dim_tim_startup",     THEME["dim_local"]),
    (dim_status_pendanaan,       "dim_status_pendanaan",THEME["dim_local"]),
    (dim_jenis_kegiatan,         "dim_jenis_kegiatan",  THEME["dim_local"]),
    (fact_ki,                    "fact_ki",             THEME["fact"]),
    (fact_startup,               "fact_startup",        THEME["fact"]),
    (fact_kolab,                 "fact_kolaborasi",     THEME["fact"]),
    (fact_pkm,                   "fact_pkm",            THEME["fact"]),
]

for df, sheet_name, color in sheets_to_add:
    add_to_master_wb(wb_master, df, sheet_name, color)

# Simpan
master_path = XL_DIR / "star_schema_fif_inovasi.xlsx"
wb_master.save(master_path)
print(f"Buku kerja tersimpan dengan {len(wb_master.sheetnames)} lembar, termasuk indeks.")''')

md("4466ed15", r'''## 5. Analisis tabel fakta dan dimensi

Jumlah karya KI dibandingkan menurut kategori dan status implementasi.''')

code("69af1bd2", r'''# Query 1: KI per Kategori × Status Implementasi

q1 = (
    fact_ki
    .merge(dim_jenis_ki[["id_jenis_ki", "nama_jenis_ki"]],
           on="id_jenis_ki", how="left")
    .merge(dim_status_implementasi_ki[
               ["id_status_implementasi", "nama_status"]],
           on="id_status_implementasi", how="left")
    .groupby(["nama_jenis_ki", "indikator_terimplementasi"])
    .agg(jumlah_ki=("jumlah_ki", "sum"))
    .reset_index()
    .sort_values(["nama_jenis_ki", "jumlah_ki"], ascending=[True, False])
)

tampilkan_tabel(q1, "Jumlah KI per Kategori × Status Implementasi")''')

md("a81430a8", r'''Jumlah startup dibandingkan menurut bidang usaha dan kelompok pembinaan.''')

code("3dd83ff3", r'''# Query 2: Startup per Bidang Usaha × Batch Pembinaan

q2 = (
    fact_pkm
    .merge(dim_tim_startup[["id_tim_startup", "nama_tim",
                             "bidang_usaha", "batch_pembinaan"]],
           on="id_tim_startup", how="left")
    .groupby(["bidang_usaha", "batch_pembinaan"])
    .agg(jumlah_startup=("jumlah_kegiatan", "sum"),
         total_mahasiswa=("jumlah_pelaksana_mahasiswa", "sum"))
    .reset_index()
    .sort_values("jumlah_startup", ascending=False)
)

tampilkan_tabel(q2, "Startup per Bidang Usaha × Batch Pembinaan")''')

md("f6b4519d", r'''Jumlah peserta inkubasi dihitung per program studi dan kampus.''')

code("f7373cc1", r'''# Query 3: Peserta Inkubasi per Prodi × Kampus

q3 = (
    fact_startup
    .merge(dim_program_studi[["id_program_studi", "kode_prodi",
                               "nama_prodi", "kampus"]],
           on="id_program_studi", how="left")
    .groupby(["nama_prodi", "kampus"])
    .agg(jumlah_peserta=("id_fakta_startup", "count"))
    .reset_index()
    .sort_values("jumlah_peserta", ascending=False)
)

tampilkan_tabel(q3, "Peserta Inkubasi per Program Studi × Kampus")''')

md("292364ca", r'''Lima mitra dengan jumlah kolaborasi tertinggi ditampilkan.''')

code("e9f1696d", r'''# Query 4: Top 5 Mitra Kolaborasi

q4 = (
    fact_kolab
    .merge(dim_mitra[["id_mitra", "nama_mitra", "sektor_industri"]],
           on="id_mitra", how="left")
    .groupby(["nama_mitra", "sektor_industri"])
    .agg(jumlah_kolaborasi=("jumlah_kolaborasi", "sum"),
         pct_terkomersialisasi=("indikator_terkomersialisasi", "mean"))
    .reset_index()
    .sort_values("jumlah_kolaborasi", ascending=False)
    .head(5)
)

q4["pct_terkomersialisasi"] = (q4["pct_terkomersialisasi"] * 100).round(0).astype(int)
tampilkan_tabel(q4, "Lima Mitra Kolaborasi")''')

md("b8481a65", r'''Jumlah tabel dan baris dirangkum untuk seluruh skema.''')

code("b5083aff", r'''tampilkan_tabel(pd.DataFrame([
    ("Dimensi", len(all_dims), sum(len(df) for df, _ in all_dims)),
    ("Fakta", len(all_facts), sum(len(df) for _, df, _ in all_facts)),
], columns=["Jenis tabel", "Jumlah tabel", "Jumlah baris"]), "Ringkasan gudang data")''')

md("cb176ef9", r'''## 6. Hasil ekspor

Buku kerja gabungan berikut memuat empat tabel fakta dan sembilan tabel dimensi untuk impor BigQuery.''')

code("d6472ffa", r'''print(f"Buku kerja untuk impor BigQuery: {master_path.relative_to(ROOT)}")''')

notebook = {
    "nbformat": 4,
    "nbformat_minor": 5,
    "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"}},
    "cells": cells,
}
path = Path(__file__).resolve().parents[1] / "notebook" / "dwh_star_schema_fif.ipynb"
with path.open("w", encoding="utf-8") as file:
    json.dump(notebook, file, ensure_ascii=False, indent=1)
    file.write("\n")
