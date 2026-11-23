@/Users/hauzanrafi/.codex/RTK.md

# Panduan kerja ETL Inovasi FIF

## 1. Penulisan kode dan notebook

- Gunakan bahasa Indonesia yang natural, ringkas, dan sesuai untuk naskah tugas akhir. Sebutkan kolom, aturan transformasi, atau hasil yang perlu dipahami pembaca.
- Beri setiap notebook satu judul utama dan header bagian bernomor sesuai urutan pengerjaan. Sebelum setiap sel kode, tulis satu atau dua kalimat Markdown yang menjelaskan kegunaannya. Contoh yang sesuai untuk notebook DWH adalah “Jumlah baris per kunci dimensi diperiksa agar penggabungan dengan tabel fakta tidak menggandakan catatan.”
- Tulis satu komentar singkat tepat di atas setiap fungsi atau metode. Jelaskan apa yang dihitung atau alasan langkah tersebut diperlukan. Pilih nama variabel yang memperjelas isi data. Hindari emoji, penanda revisi, dan komentar yang sekadar mengulang nama fungsi.
- Saat mengubah notebook DWH atau impor BigQuery, selaraskan bagian terkait di `code/build_notebook_dwh.py` atau `code/build_notebook_bq.py` agar perubahan tetap tersedia saat notebook dibuat ulang. Kedua skrip menulis notebook ke `notebook/`.

## 2. Pengolahan dan pemeriksaan data

- Pertahankan berkas Excel di `dataset/` sebagai data sumber. Terapkan aturan pembersihan di `code/etl_fif_inovasi.py`. Simpan CSV bersih di `output/` dan tabel dimensi serta fakta di `output/datawarehouse/`.
- Saat aturan ETL berubah, periksa dampaknya pada data terkait, misalnya jumlah baris sebelum dan sesudah pembersihan, nilai kosong pada kolom yang diproses, atau duplikasi kunci. Untuk perubahan DWH, periksa keunikan kunci dimensi dan kecocokan kunci asing pada tabel fakta.
- Lakukan pemeriksaan reproduksi, perbandingan dengan berkas acuan, dan pemeriksaan hash secara internal sesuai kebutuhan. Tampilkan di notebook hasil yang menjawab pertanyaan analisis, misalnya jumlah catatan kekayaan intelektual (KI) per kategori atau distribusi ukuran tim inkubasi.

## 3. Penyajian hasil EDA

- Gunakan warna biru dengan garis tepi gelap untuk histogram dan diagram batang. Tulis judul grafik, judul tabel, dan label sumbu dalam bahasa Indonesia. Jelaskan apa yang dihitung, misalnya jumlah catatan KI, jumlah startup, jumlah anggota per tim, atau persentase nilai kosong per kolom.
- Jika analisis memakai *word cloud*, gunakan palet bawaan yang berwarna-warni. Untuk visualisasi tersebut dan tabel frekuensi pendampingnya, gunakan salinan teks bersih dengan penyaringan kata umum, kata pengisi, serta nama akun jika ada. Gunakan hasil penyaringan yang sama untuk keduanya dan pertahankan teks deskripsi pada data bersih untuk analisis lain.

## 4. Cara bekerja bersama

- Jika pengguna meminta rencana terlebih dahulu, jelaskan berkas yang akan disentuh, cara pengerjaan, dan hasil yang dapat diperiksa. Tunggu persetujuan sebelum mengedit. Jika pengguna langsung meminta perubahan, kerjakan sesuai lingkup permintaan.
- Saat merapikan narasi, komentar, atau struktur notebook, pertahankan output dan nomor eksekusi yang tersimpan pada sel kode. Jalankan ulang notebook atau proses impor BigQuery jika pengguna memintanya.
- Saat pengguna meminta commit, buat commit di Git lokal. Push ke GitHub memerlukan permintaan tersendiri.
