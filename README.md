# SPK Pengadaan & Evaluasi Stok Obat — APOTEK NURANI FARMA

Aplikasi web (Flask + SQLite) untuk menentukan prioritas pengadaan obat dengan metode **AHP** (bobot kriteria)
dan **SAW** (perankingan obat).

## 1. Instalasi

Butuh Python 3.10 atau lebih baru.

```bash
cd apotek_nurani_farma
python -m venv .venv
# Windows:  .venv\Scripts\activate        macOS/Linux:  source .venv/bin/activate
pip install -r requirements.txt
```

## 2. Menjalankan

```bash
python app.py
```

Buka http://127.0.0.1:5000 . Pada jalan pertama aplikasi otomatis membuat database
(`instance/apotek.db`) dan mengimpor 50 obat dari `data/Perhitungan_AHP_SAW_Revisiii.xlsx`
sebagai Data Dasar pada periode pertama.

### Akun awal

| Username   | Password    | Role  | Hak akses                                   |
|------------|-------------|-------|---------------------------------------------|
| `admin123` | `apotek123` | Admin | Semua fitur, termasuk kelola Users          |
| `owner123` | `owner123`  | Owner | Hanya-baca (lihat hasil, cetak, unduh Excel) |

**Ganti kedua password ini** lewat menu Users sebelum aplikasi dipakai sungguhan.

## 3. Alur penggunaan

1. **Periode**: buat periode baru (opsional salin kriteria dan obat dari periode lain), lalu pilih periode aktif.
2. **Data Obat**: unduh template Excel, isi, lalu unggah. Mode unggah:
   - *Data Dasar*: mengganti seluruh data dasar periode (kriteria dan AHP dari file ikut diterapkan bila valid).
   - *Data Tambahan*: menambah obat baru; data dasar tetap.
   - *Data Simulasi*: menambah obat uji coba.
   Obat juga bisa ditambah, diubah, dan dihapus manual. Peringkat dihitung ulang otomatis.
3. **Kriteria**: ubah nama, tipe (Benefit/Cost), dan nilai perbandingan berpasangan (skala Saaty 1/9–9).
   Bila CR > 0,1 muncul peringatan bahwa penilaian tidak konsisten.
4. **Perhitungan Total / AHP / SAW**: lihat langkah perhitungan lengkap.
5. **Perangkingan**: peringkat, kategori, rekomendasi, serta **simulasi bobot** (ubah bobot kriteria dan lihat
   perubahan peringkat tanpa menyimpan apa pun).
6. **Report**: laporan siap cetak (Ctrl+P / Simpan sebagai PDF) dan unduhan Excel. Bobot simulasi ikut terbawa.
7. **Users** (Admin): tambah, ubah, nonaktifkan, dan hapus akun.

### Format angka

Input angka menerima format Indonesia maupun Inggris: `12500`, `12.500`, `12.500,50`, `12,500.50`, `Rp 12.500`.
Kata `nan` dan `inf` ditolak. Catatan: `1,500` dibaca sebagai 1,5 (koma = desimal).

## 4. Struktur proyek

```
app.py            route, hak akses, CSRF, format tampilan
models.py         model database (User, Periode, Obat, Kriteria, ...)
spk_engine.py     mesin AHP -> SAW -> ranking (tanpa database)
excel_handler.py  baca/unggah Excel, template, dan laporan Excel
templates/        halaman Jinja2 (partials/ untuk bagian bersama)
static/           css/style.css, js/*.js, img/
data/             file Excel acuan
tests/            uji otomatis
instance/         dibuat otomatis: apotek.db dan secret.key (jangan dibagikan)
uploads/          dibuat otomatis: arsip file Excel yang diunggah
```

## 5. Pengaturan (opsional, lewat variabel lingkungan)

| Variabel            | Fungsi                                                    |
|---------------------|-----------------------------------------------------------|
| `APOTEK_SECRET_KEY` | Kunci sesi. Bila kosong dibuat otomatis di `instance/secret.key`. |
| `APOTEK_DB_URI`     | URI database, contoh `sqlite:///D:/data/apotek.db`.       |
| `FLASK_DEBUG=1`     | Mode debug (hanya untuk pengembangan).                    |

Aplikasi hanya mendengarkan `127.0.0.1`. Untuk dipakai dari komputer lain di jaringan, jalankan lewat server
produksi (misalnya `waitress`) dan HTTPS; jangan ubah `host` menjadi `0.0.0.0` pada mode debug.

## 6. Pengujian otomatis

```bash
python -m unittest discover -s tests -v
```

Uji memakai database SQLite sementara, sehingga data asli di `instance/apotek.db` tidak tersentuh.
Cakupan: login, CSRF, hak akses Admin/Owner, CRUD periode, obat, kriteria, dan users, unggah dan unduh Excel,
API simulasi, perhitungan (CR file acuan 0,0211), serta kasus tepi (periode kosong, satu obat, input tidak valid,
injeksi rumus Excel).

## 7. Cadangan dan reset

- **Cadangan**: salin `instance/apotek.db` dan folder `uploads/` saat aplikasi berhenti.
- **Reset ke kondisi awal**: hentikan aplikasi, hapus `instance/apotek.db`, jalankan ulang `python app.py`.
  (Seluruh data dan akun yang pernah diubah akan hilang.)

## Tahap 7 - Drill Down & What-If di Dashboard

**Drill Down (hanya-baca)** - klik kartu KPI, batang grafik, kelompok prioritas, atau baris peringkat untuk membuka panel samping:
Ringkasan (dashboard) -> Menengah (KPI / kategori / kriteria: bobot, kontribusi, skor AHP-SAW) -> Detail obat
(atribut, rincian skor, status & catatan, riwayat). Dilengkapi breadcrumb, tombol Kembali / Atur ulang, pencarian & filter kategori.
Filter periode: `?periode=<id>` pada `/dashboard` (mode hanya-lihat, periode aktif di sesi tidak berubah).

**What-If Analysis (eksploratif)** - ubah bobot kriteria (slider/angka, normalisasi otomatis atau total wajib 100%),
pilih skenario cepat, dan/atau ubah nilai kriteria obat tertentu. Hasil dihitung ulang oleh `spk_engine.simulasi_whatif`
(logika SAW yang sama dengan perhitungan aktual) dan dibandingkan Aktual vs Simulasi (peringkat, skor, panah ↑ ↓ =, Δ skor, kategori).
Simulasi TIDAK pernah menulis ke database.

| Endpoint | Metode | Keterangan |
|---|---|---|
| `/api/dashboard/drill?jenis=kpi\|kategori\|kriteria\|obat&kunci=..&periode=..` | GET | login (Admin/Owner), hanya-baca |
| `/api/dashboard/whatif` | POST JSON | login + token CSRF; Admin/Owner; tanpa efek samping |

Berkas: `static/js/dashboard_drill.js`, `static/js/dashboard_whatif.js`, `templates/partials/drawer_drill.html`.
Uji: `python -m unittest tests.test_spk_engine` (engine murni, tanpa DB) dan `python -m unittest discover -s tests` (lengkap).

## Insight: kesimpulan tertulis per peringkat

Setiap obat pada peringkat mendapat kesimpulan tertulis otomatis (`spk_engine.insight_peringkat`) yang dibentuk dari skor V,
kontribusi tiap kriteria (bobot × r), dan selisih skor dengan peringkat tetangga. Isi: posisi dan kategori, penopang skor,
faktor penahan skor (kehilangan poin terbesar), jarak antarperingkat (diberi peringatan bila tipis), rekomendasi, serta catatan
perhatian dari data obat (stok habis, margin negatif, mendekati kedaluwarsa).

Tampil di: **Perangkingan** (kolom "Kesimpulan peringkat", klik untuk membuka, tombol Buka/Tutup semua), **panel drill down**
detail obat (Dashboard), **Report** (bagian 6 "Kesimpulan per peringkat"), dan **laporan Excel** (kolom "Kesimpulan peringkat" pada sheet Ringkasan).
Uji: `tests/test_spk_engine.py::TestInsight` dan `tests/test_app.py::TestInsight`.

## Insight periode (ringkasan)

Ringkasan tertulis satu periode dari seluruh hasil perhitungan (`spk_engine.insight_periode`): dasar penilaian (jumlah obat dan
kriteria, status CR, kriteria paling berpengaruh), hasil (tiga obat teratas, obat terendah, sebaran kategori, rentang skor),
temuan penting (faktor yang paling sering menopang kelompok Tinggi dan menahan kelompok Rendah, peringkat yang rapat, stok habis,
mendekati kedaluwarsa, margin negatif), dan saran tindakan. Seluruh kalimat dihitung dari data periode yang ditampilkan.

Tampil di: **Dashboard** dan **Perangkingan** (kartu "Insight [nama periode]"), **Report** (bagian 1, temuan dan saran),
dan **laporan Excel** (sheet Ringkasan, bagian "5. Insight Periode").
Uji: `tests/test_spk_engine.py::TestInsightPeriode` dan `tests/test_app.py::TestInsight`.
