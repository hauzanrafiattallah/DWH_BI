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

md("6cfcccdd", r'''# Pemuatan gudang data inovasi FIF ke BigQuery
Notebook ini memuat data warehouse Star Schema dari file Excel ke Google BigQuery menggunakan Service Account.

Spesifikasi:
- Project ID: tubes-dwh
- Dataset ID: tubes-dwh.fif_inovasi (fif_inovasi)
- Lokasi Dataset: US
- File Input: star_schema_fif_inovasi.xlsx (13 tabel: 9 dimensi, 4 fakta)
- Kredensial: Service Account JSON''')

md("7f93fb7c", r'''## 1. Pemasangan pustaka
Sel ini memasang paket yang dibutuhkan untuk koneksi Google Cloud BigQuery, manipulasi data, dan pembacaan file Excel.''')

code("9dcd4020", r'''import subprocess
import sys

subprocess.check_call([
    sys.executable, "-m", "pip", "install", "--quiet", "google-cloud-bigquery",
    "pandas==2.2.3", "openpyxl", "pyarrow", "db-dtypes",
])

import pandas as pd
print("Versi pandas:", pd.__version__)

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

md("d9ab9aa4", r'''## 2. Autentikasi Menggunakan Service Account
Koneksi ke BigQuery menggunakan kredensial Service Account. File JSON dapat dibaca langsung dari path lokal atau diunggah jika dijalankan pada Google Colab.''')

code("677f30f1", r'''import os
import json
import pathlib
from google.cloud import bigquery
from google.oauth2 import service_account

# Path default untuk lingkungan lokal dan Google Colab
POSSIBLE_KEY_PATHS = [
    "env/tubes-dwh-d535407fe46e.json",
    "../env/tubes-dwh-d535407fe46e.json",
    "tubes-dwh-d535407fe46e.json"
]

SERVICE_ACCOUNT_FILE = None
for p in POSSIBLE_KEY_PATHS:
    if os.path.exists(p):
        SERVICE_ACCOUNT_FILE = p
        break

# Jika dijalankan di Google Colab dan file belum tersedia, tampilkan prompt upload
if not SERVICE_ACCOUNT_FILE:
    try:
        from google.colab import files
        print("Upload file JSON Service Account:")
        uploaded_key = files.upload()
        if uploaded_key:
            SERVICE_ACCOUNT_FILE = next(iter(uploaded_key.keys()))
    except ImportError:
        pass

if not SERVICE_ACCOUNT_FILE or not os.path.exists(SERVICE_ACCOUNT_FILE):
    raise RuntimeError("File JSON Service Account tidak ditemukan.")

# Verifikasi isi file JSON Service Account
with open(SERVICE_ACCOUNT_FILE, "r", encoding="utf-8") as f:
    sa_info = json.load(f)

if sa_info.get("type") != "service_account":
    raise ValueError("File yang dimuat bukan JSON Service Account yang valid.")

# Konfigurasi BigQuery
PROJECT_ID = "tubes-dwh"
DATASET_ID = "fif_inovasi"
LOCATION = "US"

# Inisialisasi kredensial dan BigQuery Client
credentials = service_account.Credentials.from_service_account_file(
    SERVICE_ACCOUNT_FILE,
    scopes=["https://www.googleapis.com/auth/cloud-platform"]
)

client = bigquery.Client(
    project=PROJECT_ID,
    credentials=credentials,
    location=LOCATION
)

print("Autentikasi Service Account berhasil.")
print("Service Account:", sa_info.get("client_email"))
print("Project tujuan :", PROJECT_ID)
print("Dataset tujuan :", f"{PROJECT_ID}.{DATASET_ID}")
print("Location       :", LOCATION)''')

md("3891c5e5", r'''## 3. Pembacaan hasil transformasi
Membaca file Excel Star Schema yang memuat 13 tabel (9 tabel dimensi dan 4 tabel fakta).''')

code("df366701", r'''# Path default file Excel
POSSIBLE_EXCEL_PATHS = [
    "output/datawarehouse/excel/star_schema_fif_inovasi.xlsx",
    "../output/datawarehouse/excel/star_schema_fif_inovasi.xlsx",
    "star_schema_fif_inovasi.xlsx"
]

EXCEL_FILE = None
for p in POSSIBLE_EXCEL_PATHS:
    if os.path.exists(p):
        EXCEL_FILE = p
        break

if not EXCEL_FILE:
    try:
        from google.colab import files
        print("Upload file Excel Star Schema (star_schema_fif_inovasi.xlsx):")
        uploaded_excel = files.upload()
        if uploaded_excel:
            EXCEL_FILE = next(iter(uploaded_excel.keys()))
    except ImportError:
        pass

if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
    raise RuntimeError("File Excel Star Schema tidak ditemukan.")

print("File yang digunakan:", EXCEL_FILE)

# Daftar 13 tabel yang harus tersedia dalam workbook
expected_sheets = [
    "dim_waktu",
    "dim_inovasi",
    "dim_program_studi",
    "dim_mitra",
    "dim_jenis_ki",
    "dim_status_impl_ki",
    "dim_tim_startup",
    "dim_status_pendanaan",
    "dim_jenis_kegiatan",
    "fact_ki",
    "fact_startup",
    "fact_kolaborasi",
    "fact_pkm"
]

excel = pd.ExcelFile(EXCEL_FILE)
missing_sheets = set(expected_sheets) - set(excel.sheet_names)
if missing_sheets:
    raise ValueError(f"Sheet berikut tidak ditemukan: {sorted(missing_sheets)}")

dataframes = {
    sheet: pd.read_excel(EXCEL_FILE, sheet_name=sheet)
    for sheet in expected_sheets
}

tampilkan_tabel(pd.DataFrame(
    [(nama, len(df), len(df.columns)) for nama, df in dataframes.items()],
    columns=["Nama tabel", "Jumlah baris", "Jumlah kolom"],
), "Tabel dari buku kerja")''')

md("2b4548cb", r'''## 4. Periksa struktur kolom dan kualitas data
Tahap ini memastikan file yang dimuat sesuai dengan struktur Star Schema, surrogate key bersifat unik dan tidak null, serta foreign key pada fact table memiliki referensi yang valid pada tabel dimensi.''')

code("d3fda78d", r'''# Definisi kolom yang diharapkan per tabel
expected_columns = {
    "dim_waktu": ["id_waktu", "bulan", "semester", "tahun", "tahun_akademik", "triwulan"],
    "dim_inovasi": ["id_inovasi", "judul_inovasi", "kategori_inovasi", "bidang_inovasi"],
    "dim_program_studi": ["id_program_studi", "kode_prodi", "nama_prodi", "jenjang", "fakultas", "kampus"],
    "dim_mitra": ["id_mitra", "nama_mitra", "sektor_industri", "skala_mitra", "wilayah"],
    "dim_jenis_ki": ["id_jenis_ki", "kode_jenis", "nama_jenis_ki", "dasar_hukum"],
    "dim_status_impl_ki": ["id_status_implementasi", "kode_status", "nama_status", "deskripsi"],
    "dim_tim_startup": ["id_tim_startup", "nama_tim", "bidang_usaha", "batch_pembinaan", "tahun_terdaftar", "prodi_mayoritas"],
    "dim_status_pendanaan": ["id_status_pendanaan", "kode_status", "nama_status", "deskripsi"],
    "dim_jenis_kegiatan": ["id_jenis_kegiatan", "kode_jenis", "nama_jenis"],
    "fact_ki": [
        "id_fakta_ki", "id_waktu_pendaftaran", "id_waktu_implementasi", "id_jenis_ki",
        "id_status_implementasi", "id_inovasi", "id_mitra", "jumlah_ki",
        "indikator_terimplementasi", "selang_waktu_impl_hari", "flag_aplikasi_tanpa_objek"
    ],
    "fact_startup": [
        "id_fakta_startup", "id_waktu_periode", "id_tim_startup", "id_status_pendanaan",
        "id_program_studi", "nama_peserta", "nim_peserta", "jumlah_tim", "is_nim_duplikat"
    ],
    "fact_kolaborasi": [
        "id_fakta_kolaborasi", "id_waktu_mulai", "id_mitra", "id_inovasi",
        "id_program_studi", "jumlah_kolaborasi", "indikator_terkomersialisasi",
        "nama_kontributor", "nama_mitra_text"
    ],
    "fact_pkm": [
        "id_fakta_penelitian", "id_waktu", "id_program_studi", "id_jenis_kegiatan",
        "id_inovasi", "id_tim_startup", "jumlah_kegiatan", "indikator_bermuara_startup",
        "jumlah_pelaksana_mahasiswa", "jumlah_pelaksana_dosen", "nama_startup"
    ]
}

# 1. Validasi kesesuaian kolom
for table, cols in expected_columns.items():
    actual = list(dataframes[table].columns)
    if actual != cols:
        raise ValueError(
            f"Struktur kolom {table} tidak sesuai.\n"
            f"Seharusnya: {cols}\n"
            f"Ditemukan : {actual}"
        )

# 2. Validasi surrogate key unik dan tidak null
surrogate_keys = [
    ("dim_waktu", "id_waktu"),
    ("dim_inovasi", "id_inovasi"),
    ("dim_program_studi", "id_program_studi"),
    ("dim_mitra", "id_mitra"),
    ("dim_jenis_ki", "id_jenis_ki"),
    ("dim_status_impl_ki", "id_status_implementasi"),
    ("dim_tim_startup", "id_tim_startup"),
    ("dim_status_pendanaan", "id_status_pendanaan"),
    ("dim_jenis_kegiatan", "id_jenis_kegiatan"),
    ("fact_ki", "id_fakta_ki"),
    ("fact_startup", "id_fakta_startup"),
    ("fact_kolaborasi", "id_fakta_kolaborasi"),
    ("fact_pkm", "id_fakta_penelitian")
]

for table, key in surrogate_keys:
    df = dataframes[table]
    if df[key].isna().any() or df[key].duplicated().any():
        raise ValueError(f"{table}.{key} harus unik dan tidak boleh kosong.")

# 3. Validasi foreign key referensial integrity
fk_validations = [
    ("fact_ki", "id_waktu_pendaftaran", "dim_waktu", "id_waktu"),
    ("fact_ki", "id_jenis_ki", "dim_jenis_ki", "id_jenis_ki"),
    ("fact_ki", "id_status_implementasi", "dim_status_impl_ki", "id_status_implementasi"),
    ("fact_ki", "id_inovasi", "dim_inovasi", "id_inovasi"),
    ("fact_startup", "id_waktu_periode", "dim_waktu", "id_waktu"),
    ("fact_startup", "id_status_pendanaan", "dim_status_pendanaan", "id_status_pendanaan"),
    ("fact_kolaborasi", "id_waktu_mulai", "dim_waktu", "id_waktu"),
    ("fact_kolaborasi", "id_inovasi", "dim_inovasi", "id_inovasi"),
    ("fact_pkm", "id_waktu", "dim_waktu", "id_waktu"),
    ("fact_pkm", "id_jenis_kegiatan", "dim_jenis_kegiatan", "id_jenis_kegiatan")
]

for f_tbl, f_col, d_tbl, d_col in fk_validations:
    valid_keys = set(dataframes[d_tbl][d_col].dropna())
    f_vals = dataframes[f_tbl][f_col].dropna()
    invalid = set(f_vals) - valid_keys
    if invalid:
        raise ValueError(f"Foreign key {f_tbl}.{f_col} tidak valid terhadap {d_tbl}.{d_col}: {invalid}")

print("Validasi struktur, surrogate key, dan foreign key berhasil.")''')

md("1d783335", r'''## 5. Buat atau verifikasi dataset BigQuery
Memastikan dataset target sudah tersedia pada project BigQuery dengan lokasi yang sesuai.''')

code("47789a40", r'''dataset_ref = bigquery.Dataset(f"{PROJECT_ID}.{DATASET_ID}")
dataset_ref.location = LOCATION

try:
    client.get_dataset(dataset_ref)
    print(f"Dataset sudah tersedia: {PROJECT_ID}.{DATASET_ID}")
except Exception:
    try:
        client.create_dataset(dataset_ref, exists_ok=True)
        print(f"Dataset berhasil dibuat: {PROJECT_ID}.{DATASET_ID}")
    except Exception as exc:
        raise RuntimeError(
            f"Gagal mengakses atau membuat dataset {PROJECT_ID}.{DATASET_ID}. "
            "Periksa Project ID, BigQuery API, izin akun, dan LOCATION."
        ) from exc''')

md("dddf72e7", r'''## 6. Tentukan skema BigQuery
Skema didefinisikan secara eksplisit untuk menjamin konsistensi tipe data di BigQuery tanpa bergantung pada inferensi otomatis.''')

code("4740b2ac", r'''SCHEMAS = {
    "dim_waktu": [
        bigquery.SchemaField("id_waktu", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("bulan", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("semester", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("tahun", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("tahun_akademik", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("triwulan", "STRING", mode="NULLABLE"),
    ],
    "dim_inovasi": [
        bigquery.SchemaField("id_inovasi", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("judul_inovasi", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("kategori_inovasi", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("bidang_inovasi", "STRING", mode="NULLABLE"),
    ],
    "dim_program_studi": [
        bigquery.SchemaField("id_program_studi", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("kode_prodi", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("nama_prodi", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("jenjang", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("fakultas", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("kampus", "STRING", mode="NULLABLE"),
    ],
    "dim_mitra": [
        bigquery.SchemaField("id_mitra", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("nama_mitra", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("sektor_industri", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("skala_mitra", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("wilayah", "STRING", mode="NULLABLE"),
    ],
    "dim_jenis_ki": [
        bigquery.SchemaField("id_jenis_ki", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("kode_jenis", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("nama_jenis_ki", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("dasar_hukum", "STRING", mode="NULLABLE"),
    ],
    "dim_status_impl_ki": [
        bigquery.SchemaField("id_status_implementasi", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("kode_status", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("nama_status", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("deskripsi", "STRING", mode="NULLABLE"),
    ],
    "dim_tim_startup": [
        bigquery.SchemaField("id_tim_startup", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("nama_tim", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("bidang_usaha", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("batch_pembinaan", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("tahun_terdaftar", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("prodi_mayoritas", "STRING", mode="NULLABLE"),
    ],
    "dim_status_pendanaan": [
        bigquery.SchemaField("id_status_pendanaan", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("kode_status", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("nama_status", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("deskripsi", "STRING", mode="NULLABLE"),
    ],
    "dim_jenis_kegiatan": [
        bigquery.SchemaField("id_jenis_kegiatan", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("kode_jenis", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("nama_jenis", "STRING", mode="NULLABLE"),
    ],
    "fact_ki": [
        bigquery.SchemaField("id_fakta_ki", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("id_waktu_pendaftaran", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_waktu_implementasi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_jenis_ki", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_status_implementasi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_inovasi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_mitra", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("jumlah_ki", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("indikator_terimplementasi", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("selang_waktu_impl_hari", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("flag_aplikasi_tanpa_objek", "BOOL", mode="NULLABLE"),
    ],
    "fact_startup": [
        bigquery.SchemaField("id_fakta_startup", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("id_waktu_periode", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_tim_startup", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_status_pendanaan", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_program_studi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("nama_peserta", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("nim_peserta", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("jumlah_tim", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("is_nim_duplikat", "BOOL", mode="NULLABLE"),
    ],
    "fact_kolaborasi": [
        bigquery.SchemaField("id_fakta_kolaborasi", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("id_waktu_mulai", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_mitra", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_inovasi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_program_studi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("jumlah_kolaborasi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("indikator_terkomersialisasi", "BOOL", mode="NULLABLE"),
        bigquery.SchemaField("nama_kontributor", "STRING", mode="NULLABLE"),
        bigquery.SchemaField("nama_mitra_text", "STRING", mode="NULLABLE"),
    ],
    "fact_pkm": [
        bigquery.SchemaField("id_fakta_penelitian", "INT64", mode="REQUIRED"),
        bigquery.SchemaField("id_waktu", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_program_studi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_jenis_kegiatan", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_inovasi", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("id_tim_startup", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("jumlah_kegiatan", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("indikator_bermuara_startup", "BOOL", mode="NULLABLE"),
        bigquery.SchemaField("jumlah_pelaksana_mahasiswa", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("jumlah_pelaksana_dosen", "INT64", mode="NULLABLE"),
        bigquery.SchemaField("nama_startup", "STRING", mode="NULLABLE"),
    ]
}

print(f"Skema eksplisit telah didefinisikan untuk {len(SCHEMAS)} tabel.")''')

md("11497b0e", r'''## 7. Pemuatan tabel ke BigQuery
Memuat tabel dimensi terlebih dahulu, kemudian tabel fakta. Operasi menggunakan WRITE_TRUNCATE untuk mengganti isi tabel jika sudah ada.''')

code("58d6c7b2", r'''LOAD_ORDER = [
    # Dimensi
    "dim_waktu",
    "dim_inovasi",
    "dim_program_studi",
    "dim_mitra",
    "dim_jenis_ki",
    "dim_status_impl_ki",
    "dim_tim_startup",
    "dim_status_pendanaan",
    "dim_jenis_kegiatan",
    # Fakta
    "fact_ki",
    "fact_startup",
    "fact_kolaborasi",
    "fact_pkm"
]

load_results = []

for table_name in LOAD_ORDER:
    table_id = f"{PROJECT_ID}.{DATASET_ID}.{table_name}"
    df = dataframes[table_name].copy()
    
    # Normalisasi tipe data agar selaras dengan skema BigQuery
    schema_fields = {f.name: f.field_type for f in SCHEMAS[table_name]}
    for col in df.columns:
        ftype = schema_fields.get(col)
        if ftype == "INT64":
            df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")
        elif ftype == "STRING":
            df[col] = df[col].apply(
                lambda x: str(int(x)) if isinstance(x, float) and x.is_integer() else (str(x) if pd.notna(x) else None)
            )
        elif ftype == "BOOL":
            df[col] = df[col].astype("boolean")
        elif ftype == "FLOAT64":
            df[col] = pd.to_numeric(df[col], errors="coerce").astype("float64")
            
    job_config = bigquery.LoadJobConfig(
        write_disposition="WRITE_TRUNCATE",
        schema=SCHEMAS[table_name]
    )
    
    load_job = client.load_table_from_dataframe(df, table_id, job_config=job_config)
    load_job.result()
    
    destination_table = client.get_table(table_id)
    load_results.append({
        "nama_tabel": table_name,
        "baris_dimuat": destination_table.num_rows,
        "status": "Sukses"
    })

summary_df = pd.DataFrame(load_results)
tampilkan_tabel(summary_df, "Hasil pemuatan tabel ke BigQuery")''')

md("836fb5f7", r'''## 8. Verifikasi tabel di BigQuery
Memeriksa jumlah baris yang tersimpan pada masing-masing tabel langsung melalui query BigQuery.''')

code("eac1e650", r'''union_queries = [
    f"SELECT '{tbl}' AS nama_tabel, COUNT(*) AS jumlah_record FROM `{PROJECT_ID}.{DATASET_ID}.{tbl}`"
    for tbl in LOAD_ORDER
]
verification_sql = "\nUNION ALL\n".join(union_queries) + "\nORDER BY nama_tabel"

verification_df = client.query(verification_sql).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(verification_df, "Jumlah baris di BigQuery")''')

md("a79bf312", r'''## 9. Analisis tabel fakta dan dimensi

Jumlah KI dihitung menurut jenis karya, status DJKI, dan status implementasi.''')

code("447cf129", r'''# Query 1: Analisis Kekayaan Intelektual berdasarkan Kategori dan Status Implementasi
query_ki = f"""
SELECT
    j.nama_jenis_ki AS jenis_ki,
    s.nama_status AS status_djki,
    f.indikator_terimplementasi,
    COUNT(f.id_fakta_ki) AS jumlah_ki
FROM `{PROJECT_ID}.{DATASET_ID}.fact_ki` AS f
JOIN `{PROJECT_ID}.{DATASET_ID}.dim_jenis_ki` AS j
    ON f.id_jenis_ki = j.id_jenis_ki
JOIN `{PROJECT_ID}.{DATASET_ID}.dim_status_impl_ki` AS s
    ON f.id_status_implementasi = s.id_status_implementasi
GROUP BY jenis_ki, status_djki, f.indikator_terimplementasi
ORDER BY jenis_ki, jumlah_ki DESC
"""

df_res_ki = client.query(query_ki).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(df_res_ki, "Hasil Analisis Kekayaan Intelektual")''')

md("9213eb61", r'''Jumlah peserta dan tim inkubasi dihitung menurut program studi, kampus, dan kelompok pembinaan.''')

code("0abd9f70", r'''# Query 2: Analisis Startup Inkubasi berdasarkan Program Studi dan Kampus
query_startup = f"""
SELECT
    p.nama_prodi,
    p.kampus,
    t.batch_pembinaan,
    COUNT(f.id_fakta_startup) AS jumlah_peserta,
    COUNT(DISTINCT f.id_tim_startup) AS jumlah_tim_unik
FROM `{PROJECT_ID}.{DATASET_ID}.fact_startup` AS f
LEFT JOIN `{PROJECT_ID}.{DATASET_ID}.dim_tim_startup` AS t
    ON f.id_tim_startup = t.id_tim_startup
LEFT JOIN `{PROJECT_ID}.{DATASET_ID}.dim_program_studi` AS p
    ON f.id_program_studi = p.id_program_studi
GROUP BY p.nama_prodi, p.kampus, t.batch_pembinaan
ORDER BY jumlah_peserta DESC
"""

df_res_startup = client.query(query_startup).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(df_res_startup, "Hasil Analisis Startup Inkubasi")''')

md("a70de5f3", r'''Jumlah kolaborasi dan persentase komersialisasi dibandingkan antarsektor mitra.''')

code("a78638f1", r'''# Query 3: Analisis Kolaborasi Industri dan Tingkat Komersialisasi
query_kolaborasi = f"""
SELECT
    m.sektor_industri,
    COUNT(k.id_fakta_kolaborasi) AS total_kolaborasi,
    COUNTIF(k.indikator_terkomersialisasi = TRUE) AS kolaborasi_terkomersialisasi,
    ROUND(COUNTIF(k.indikator_terkomersialisasi = TRUE) / COUNT(k.id_fakta_kolaborasi) * 100, 2) AS persentase_komersialisasi
FROM `{PROJECT_ID}.{DATASET_ID}.fact_kolaborasi` AS k
JOIN `{PROJECT_ID}.{DATASET_ID}.dim_mitra` AS m
    ON k.id_mitra = m.id_mitra
GROUP BY m.sektor_industri
ORDER BY total_kolaborasi DESC
"""

df_res_kolaborasi = client.query(query_kolaborasi).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(df_res_kolaborasi, "Hasil Analisis Kolaborasi Industri")''')

md("940029db", r'''## 10. Pengukuran kinerja inovasi FIF

Empat indikator mencakup kolaborasi industri, kegiatan penelitian dan PkM yang menghasilkan startup, kekayaan intelektual, serta tim startup menurut status pendanaan.''')

md("f74ead0f", r'''### 10.1 KPI 1 (PB1) - Kolaborasi Industri

Jumlah kolaborasi dan persentase kolaborasi yang menghasilkan komersialisasi dihitung per mitra.''')

code("c165b7d9", r'''query_kpi1 = f"""
SELECT
    COALESCE(m.nama_mitra, 'Mitra Tidak Teridentifikasi') AS nama_mitra,
    m.sektor_industri,
    COUNT(k.id_fakta_kolaborasi) AS total_kolaborasi,
    COUNT(DISTINCT k.id_inovasi) AS total_inovasi_dilibatkan,
    COUNTIF(k.indikator_terkomersialisasi = TRUE) AS jumlah_inovasi_dikomersialisasikan,
    ROUND(COUNTIF(k.indikator_terkomersialisasi = TRUE) / COUNT(k.id_fakta_kolaborasi) * 100, 2) AS persentase_komersialisasi
FROM `{PROJECT_ID}.{DATASET_ID}.fact_kolaborasi` AS k
LEFT JOIN `{PROJECT_ID}.{DATASET_ID}.dim_mitra` AS m
    ON k.id_mitra = m.id_mitra
GROUP BY nama_mitra, m.sektor_industri
ORDER BY total_kolaborasi DESC, jumlah_inovasi_dikomersialisasikan DESC
LIMIT 15;
"""

df_kpi1 = client.query(query_kpi1).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(df_kpi1, "KPI 1 - Kolaborasi Industri per Mitra")''')

md("ac683d9a", r'''### 10.2 KPI 3 (PB3) - Jumlah Penelitian dan PkM yang Memiliki Startup

Jumlah dan persentase kegiatan yang bermuara pada startup dihitung per jenis kegiatan.''')

code("37ac9321", r'''query_kpi3 = f"""
SELECT
    jk.nama_jenis AS jenis_kegiatan,
    COUNT(p.id_fakta_penelitian) AS total_kegiatan,
    COUNTIF(p.indikator_bermuara_startup = TRUE) AS jumlah_bermuara_startup,
    COUNTIF(p.indikator_bermuara_startup = FALSE) AS jumlah_belum_bermuara_startup,
    ROUND(COUNTIF(p.indikator_bermuara_startup = TRUE) / COUNT(p.id_fakta_penelitian) * 100, 2) AS rasio_bermuara_startup_persen,
    SUM(p.jumlah_pelaksana_mahasiswa) AS total_mahasiswa_terlibat
FROM `{PROJECT_ID}.{DATASET_ID}.fact_pkm` AS p
JOIN `{PROJECT_ID}.{DATASET_ID}.dim_jenis_kegiatan` AS jk
    ON p.id_jenis_kegiatan = jk.id_jenis_kegiatan
GROUP BY jk.nama_jenis
ORDER BY total_kegiatan DESC;
"""

df_kpi3 = client.query(query_kpi3).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(df_kpi3, "KPI 3 - Penelitian dan PkM yang Memiliki Startup")''')

md("3d667caf", r'''### 10.3 KPI 4 (PB4) - Jumlah Kekayaan Intelektual

Jumlah karya KI dan status implementasinya dirangkum menurut jenis KI dan status DJKI.''')

code("7a7f63b1", r'''query_kpi4 = f"""
SELECT
    j.nama_jenis_ki AS jenis_ki,
    s.nama_status AS status_djki,
    COUNT(f.id_fakta_ki) AS total_ki,
    COUNTIF(f.indikator_terimplementasi LIKE 'Implementasi Penuh%' OR f.indikator_terimplementasi LIKE 'Diaplikasikan%') AS jumlah_ki_terimplementasi,
    COUNTIF(f.indikator_terimplementasi LIKE 'Implementasi Penuh%' OR f.indikator_terimplementasi LIKE 'Dikomersialisasikan%') AS jumlah_ki_dikomersialisasikan,
    COUNTIF(f.indikator_terimplementasi = 'Belum Terimplementasi') AS jumlah_ki_belum_terimplementasi,
    ROUND(COUNTIF(f.indikator_terimplementasi != 'Belum Terimplementasi') / COUNT(f.id_fakta_ki) * 100, 2) AS persentase_implementasi
FROM `{PROJECT_ID}.{DATASET_ID}.fact_ki` AS f
JOIN `{PROJECT_ID}.{DATASET_ID}.dim_jenis_ki` AS j
    ON f.id_jenis_ki = j.id_jenis_ki
JOIN `{PROJECT_ID}.{DATASET_ID}.dim_status_impl_ki` AS s
    ON f.id_status_implementasi = s.id_status_implementasi
GROUP BY jenis_ki, status_djki
ORDER BY total_ki DESC;
"""

df_kpi4 = client.query(query_kpi4).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(df_kpi4, "KPI 4 - Kekayaan Intelektual per Jenis dan Status Implementasi")''')

md("7ee53820", r'''### 10.4 KPI 5 (PB5) - Jumlah Tim Startup per Status Pendanaan

Jumlah tim unik, peserta, dan rata-rata anggota per tim dihitung per status pendanaan.''')

code("0c75b31b", r'''query_kpi5 = f"""
SELECT
    sp.nama_status AS status_pendanaan_inkubasi,
    sp.kode_status,
    COUNT(DISTINCT f.id_tim_startup) AS jumlah_tim_startup,
    COUNT(f.id_fakta_startup) AS jumlah_anggota_mahasiswa,
    ROUND(COUNT(f.id_fakta_startup) / NULLIF(COUNT(DISTINCT f.id_tim_startup), 0), 1) AS rata_rata_anggota_per_tim
FROM `{PROJECT_ID}.{DATASET_ID}.fact_startup` AS f
JOIN `{PROJECT_ID}.{DATASET_ID}.dim_status_pendanaan` AS sp
    ON f.id_status_pendanaan = sp.id_status_pendanaan
GROUP BY status_pendanaan_inkubasi, sp.kode_status
ORDER BY jumlah_tim_startup DESC;
"""

df_kpi5 = client.query(query_kpi5).to_dataframe(create_bqstorage_client=False)
tampilkan_tabel(df_kpi5, "KPI 5 - Jumlah Tim Startup per Status Pendanaan")''')

md("09e97a85", r'''## 11. Catatan penggunaan, izin, dan keamanan
- Project ID: Gunakan Project ID 'tubes-dwh' (bukan display name).
- Identitas eksekusi: Operasi BigQuery dijalankan menggunakan Service Account 'colab-bigquery-loader@tubes-dwh.iam.gserviceaccount.com'.
- Izin minimum yang disarankan: Peran BigQuery Job User pada level project dan BigQuery Data Editor pada dataset 'fif_inovasi'.
- Lokasi dataset: LOCATION disetel ke 'US' sesuai konfigurasi dataset pada Google Cloud.
- Penimpaan data: WRITE_TRUNCATE mengganti seluruh isi tabel target saat dimuat ulang.
- Surrogate key: Surrogate key yang sudah dibentuk pada tahap transformasi dimuat langsung ke BigQuery tanpa auto-increment ulang.
- Keamanan kunci privat: File JSON kredensial tidak boleh diunggah ke repositori publik (tambahkan folder env/ dan *.json ke .gitignore).''')

notebook = {
    "nbformat": 4,
    "nbformat_minor": 5,
    "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"}},
    "cells": cells,
}
path = Path(__file__).resolve().parents[1] / "notebook" / "import_bigquery_fif_inovasi.ipynb"
with path.open("w", encoding="utf-8") as file:
    json.dump(notebook, file, ensure_ascii=False, indent=1)
    file.write("\n")
