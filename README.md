# Pengganti Rumus Excel dengan Python

> **"Banyak rumus Excel bingung ngapalinnya, siapa tau bisa diakalin."**

Repository ini berisi kumpulan skrip Python sederhana untuk membantu kamu yang sering mengolah data di Excel—seperti daftar transaksi, data master produk, atau rekap bulanan—tapi sering lelah menghafal rumus panjang atau pusing menghadapi error seperti `#N/A`, `#REF!`, maupun salah blok *range*.

Pada tahap awal ini, tersedia **2 skrip utama** menggunakan Python, `pandas`, dan `openpyxl`:

1. **`recipes/01_vlookup_merge.py`** — Pengganti `VLOOKUP` / `XLOOKUP` untuk menggabungkan data transaksi dengan tabel master produk.

2. **`recipes/02_sumifs_groupby.py`** — Pengganti `SUMIFS` + `COUNTIFS` untuk menghitung total omzet, total kuantitas, dan jumlah transaksi per kategori serta status pembayaran.

## Penjelasan Singkat Istilah

* **Python:** Bahasa pemrograman yang dipakai untuk menjalankan perintah berulang secara otomatis (misalnya membaca file Excel, merapikan data, menggabungkan tabel, lalu menyimpan hasilnya).

* **`pandas`:** *Library* Python untuk mengolah tabel data (mirip bekerja dengan tabel/kolom di Excel, tetapi lewat kode).

* **`openpyxl`:** *Library* pendukung agar Python bisa membaca dan menulis file Excel berekstensi `.xlsx`.

## Kapan Pakai Skrip Ini vs. Tetap Pakai Excel?

* **Cocok pakai skrip Python ini jika:**

  * Kamu sering melakukan rekap berulang (harian, mingguan, atau bulanan) dengan struktur kolom yang sama.

  * Data cukup banyak atau rumus Excel mulai terasa berat dan rawan salah tarik/salah *range*.

  * Data sering memiliki masalah kecil seperti spasi berlebih (`" PRD002 "`), angka yang terbaca sebagai teks, atau sel kosong.

* **Tetap pakai Excel biasa jika:**

  * Data sedikit, bersifat sekali pakai, dan lebih cepat diedit langsung di spreadsheet.

  * File perlu diedit kolaboratif secara langsung oleh tim non-teknis di Excel.

## Padanan Cepat: Rumus Excel vs. Skrip di Repo Ini

| Kebutuhan di Excel | Rumus Excel Umum | Skrip di Repo Ini | 
| ----- | ----- | ----- | 
| Mengambil informasi dari tabel master | `=VLOOKUP(B2, Master!A:D, 2, FALSE)` | `recipes/01_vlookup_merge.py` | 
| Menjumlahkan & menghitung baris bersyarat | `=SUMIFS(...)` & `=COUNTIFS(...)` | `recipes/02_sumifs_groupby.py` | 

## Bedah Sintaks Skrip

Bagian ini menjelaskan maksud sintaks utama di dalam kedua skrip agar kamu tidak sekadar menyalin kode, tetapi juga paham cara kerjanya.

### 1. Bedah Sintaks `recipes/01_vlookup_merge.py`

* **`Path(__file__).resolve().parent.parent`**
  Menentukan lokasi folder utama (*root*) proyek secara otomatis berdasarkan posisi file skrip ini berada. Tujuannya agar skrip tetap bisa menemukan folder `data/` dan `output/` meskipun dijalankan dari direktori yang berbeda.

* **`pd.read_excel(..., dtype={"kode_produk": str})`**
  Membaca file `.xlsx` menjadi tabel (`DataFrame`) di `pandas`. Argumen `dtype={"kode_produk": str}` memaksa kolom `kode_produk` dibaca sebagai teks (`string`), sehingga kode seperti `001` tidak berubah menjadi angka `1` dan kehilangan nol di depannya.

* **`.str.strip()`**
  Menghapus spasi kosong yang tidak sengaja tersisa di awal atau akhir teks pada kolom `kode_produk` (misalnya `" PRD002 "` menjadi `"PRD002"`). Di Excel, spasi tersembunyi sering membuat `VLOOKUP` gagal mencocokkan data.

* **`.drop_duplicates(subset=["kode_produk"], keep="first")`**
  Memastikan setiap `kode_produk` di tabel master hanya muncul sekali (mengambil baris pertama yang ditemukan) agar proses penggabungan tidak menggandakan baris transaksi secara tidak sengaja.

* **`.merge(..., on="kode_produk", how="left")`**
  Inti pengganti `VLOOKUP` / `XLOOKUP` dengan pencocokan persis (*exact match*). Kolom `kode_produk` dipakai sebagai kunci penghubung, dan `how="left"` berarti semua baris dari tabel kiri (`transaksi`) tetap dipertahankan meskipun pasangannya tidak ditemukan di tabel kanan (`produk`).

* **`.isna().sum()`**
  Menghitung berapa banyak baris yang nilai kolomnya masih kosong (`NaN`), misalnya untuk mendeteksi `kode_produk` yang belum terdaftar di tabel master.

### 2. Bedah Sintaks `recipes/02_sumifs_groupby.py`

* **`.fillna("Tanpa Kategori")`**
  Mengisi sel kosong (`NaN`) dengan teks pengganti (seperti `"Tanpa Kategori"` atau `"Tidak Diketahui"`) agar kelompok rekap tetap rapi dan sel kosong tidak terlewat atau membingungkan saat dibaca.

* **`pd.to_numeric(..., errors="coerce").fillna(0)`**
  Mengubah nilai di kolom angka (`qty` dan `total_bayar`) menjadi tipe numerik agar bisa dijumlahkan. Jika ada teks aneh atau data rusak yang tidak bisa diubah jadi angka, `errors="coerce"` mengubahnya menjadi `NaN`, lalu `.fillna(0)` menggantinya dengan `0` agar skrip tidak berhenti karena error tipe data.

* **`.groupby(["kategori", "status_bayar"], as_index=False)`**
  Mengelompokkan baris data berdasarkan kombinasi `kategori` dan `status_bayar` (mirip cara kerja pengelompokan pada Pivot Table atau kriteria pada `SUMIFS`/`COUNTIFS`). `as_index=False` membuat kolom pengelompokan tetap menjadi kolom biasa saat disimpan ke Excel.

* **`.agg(...)`**
  Menghitung beberapa ringkasan sekaligus dalam satu langkah:
  * `jumlah_transaksi=("kode_produk", "count")` — menghitung jumlah data/baris (mirip `COUNTIFS`).
  * `total_qty=("qty", "sum")` — menjumlahkan kuantitas (mirip `SUMIFS`).
  * `total_omzet=("total_bayar", "sum")` — menjumlahkan nilai transaksi (mirip `SUMIFS`).

* **`.sort_values(by="total_omzet", ascending=False)`**
  Mengurutkan hasil rekap berdasarkan `total_omzet` dari yang terbesar ke terkecil (`ascending=False`). Jika ingin dari kecil ke besar, ubah menjadi `ascending=True`.

## Struktur Folder

```
excel-formula-alternatives-py/
├── README.md
├── requirements.txt
├── buat_data_dummy.py
├── data/
│   ├── master_produk.xlsx
│   └── penjualan_bulanan.xlsx
├── recipes/
│   ├── 01_vlookup_merge.py
│   └── 02_sumifs_groupby.py
└── output/

```

## Cara Menjalankan (Dari Awal)

### 1. Masuk ke Folder Proyek

Buka terminal (PowerShell di Windows atau Terminal di Linux/macOS), lalu masuk ke folder proyek:

```
cd path/ke/excel-formula-alternatives-py

```

### 2. Aktifkan Virtual Environment

* **Windows (PowerShell):**

  ```
  .\.venv\Scripts\Activate.ps1
  
  ```

* **Linux / macOS:**

  ```
  source .venv/bin/activate
  
  ```

Jika aktif, biasanya muncul tanda `(.venv)` di awal baris terminal.

### 3. Install Dependensi

```
pip install -r requirements.txt

```

### 4. Siapkan Data & Jalankan Skrip

Pastikan file berikut ada di folder `data/`:

* `data/master_produk.xlsx`

* `data/penjualan_bulanan.xlsx`

Jika belum punya file contoh, jalankan generator data dummy terlebih dahulu:

```
python .\buat_data_dummy.py

```

Setelah itu, jalankan skrip secara berurutan:

```
python .\recipes\01_vlookup_merge.py
python .\recipes\02_sumifs_groupby.py

```

### 5. Periksa Hasil di Folder `output/`

* `output/01_penjualan_lengkap.xlsx` — Data transaksi yang sudah digabung dengan informasi produk dari `master_produk.xlsx`.

* `output/02_rekap_sumifs.xlsx` — Tabel ringkasan jumlah transaksi, total kuantitas, dan total omzet berdasarkan `kategori` dan `status_bayar`.

## Hal Penting untuk Pemula

1. **Tutup file `.xlsx` sebelum menjalankan skrip:** Jika file di folder `output/` sedang terbuka di aplikasi Excel, proses penyimpanan bisa gagal karena file sedang dikunci.

2. **Spasi dan angka nol di depan kode:** Di Excel, kode seperti `001` sering berubah menjadi `1`, atau ada spasi di awal/akhir teks. Skrip `01_vlookup_merge.py` membaca `kode_produk` sebagai teks dan membersihkan spasi berlebih secara otomatis.

3. **Kode yang belum ada di tabel master:** Baris transaksi tetap disimpan dan kolom informasi produk dibiarkan kosong agar mudah ditelusuri, bukan langsung menghentikan seluruh proses.

## Catatan Keamanan Data

Jangan mengunggah data asli yang bersifat rahasia atau sensitif (seperti data pelanggan, gaji, atau laporan keuangan asli) ke repository publik. Gunakan data contoh atau data dummy saat menguji dan membagikan repository.