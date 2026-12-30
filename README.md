# V5.3 · Desain "Spektrum" + algoritma "Margin Berjarak Aman"

## Algoritma komisi: "Margin Berjarak Aman"
- Margin master = **margin bersih** (sudah dikurangi komisi affiliate awal). Margin sebelum affiliate = margin master + biaya komisi awal.
- **Aturan pokok:** setelah komisi baru, sisa margin ≥ k × komisi, dengan k > 1. Komisi tidak pernah melebihi sisa margin dan tidak mepet dengannya.
  - Agresif k = 1,25 (komisi maks ~44% margin) · Seimbang k = 1,5 (40%) · Konservatif k = 2 (~33%)
- Tiap produk disesuaikan ke batas komisinya = margin sebelum affiliate ÷ (1 + k), dibulatkan ke bawah ke kelipatan 1%:
  **NAIK** bila komisi awal di bawah batas, **TURUNKAN** bila di atas, **TETAP** bila sudah pas, **NONAKTIF** bila 1% pun tidak muat.
- Opsi tambahan: margin minimum Rupiah, batas komisi, batas kenaikan per evaluasi.
- Uji: `python test_v53.py` (contoh kasus + 60.000 kasus acak).

## Riwayat permanen (Neon Postgres, gratis)
- Jika `DATABASE_URL` diisi di **Streamlit → Settings → Secrets**, semua upload, snapshot, dan perubahan master disimpan permanen di Neon Postgres. Tidak hilang saat app restart, PC mati, atau server berhenti.
- Jika kosong, app tetap jalan dengan SQLite sementara (seperti sebelumnya). Lencana di sidebar menunjukkan mode yang aktif.
- Format secrets:
  ```toml
  DATABASE_URL = "postgresql://USER:PASSWORD@HOST/neondb?sslmode=require"
  ```
- Jangan pernah menaruh `DATABASE_URL` di GitHub. `.streamlit/secrets.toml` sudah ada di `.gitignore`.
- **Hapus data** (tab Mapping & histori → "Hapus data tersimpan"): hapus satu upload, satu master beserta riwayatnya, atau semua data. Wajib ketik konfirmasi (`HAPUS`, nama file master, atau `HAPUS SEMUA`). Saat satu upload dihapus, riwayat perubahan upload sesudahnya dihitung ulang terhadap upload sebelumnya, dan bila yang dihapus upload terbaru, analisis kembali memakai upload sebelumnya.
- Tab **Perubahan master** menampilkan perubahan setiap upload dibanding upload sebelumnya (komisi, harga, HPP, biaya affiliate, margin, SKU baru/hilang). Tab **Mapping & histori** menampilkan semua upload tersimpan.

## Pengenalan kolom master (urutan sama dengan program asli)
1. **Mapping manual / posisi standar** (D, E, N, CC, DA, DB, DH, EM, FL, FM, FS).
2. Bila posisi standar gagal: **judul kolom** (SKU, NAMA, HPP; di bagian SHOP TOKOPEDIA dan SHOPEE: HARGA JUAL (INC), AFF, L/R) bila terverifikasi.
3. Bila tidak ada judul kolom: **tebakan geser kolom** (program asli), tetapi tebakan yang kolom SKU-nya jelas salah (nilai berulang, mis. angka "1") ditolak.
- **Mode paket bundling** hanya aktif bila nama sheet mengandung PAKET/BUNDLING **dan** bentuknya benar-benar daftar paket (blok yang baris pertamanya berharga). Sheet lain dibaca seperti program asli.
- `PARSER_VERSION` di `engine.py` ikut masuk sidik file, jadi saat cara baca diperbarui, file yang sama diproses ulang.

## Laporan pembacaan (berlaku untuk semua master)
Setiap upload menghasilkan laporan per sheet yang disimpan bersama snapshot:
- **Status sheet:** DIPROSES, DILEWATI (sheet hijau yang gagal dikenali, dengan alasan), atau TIDAK HIJAU (tab tidak hijau tetapi berisi judul SKU dan HARGA JUAL (INC)).
- **Cara kolom dikenali:** Judul kolom, Posisi standar, Tebakan geser kolom (diberi peringatan), atau Mapping manual.
- **Jumlah:** produk, produk OK, produk perlu validasi, baris komponen/keterangan yang dilewati.
- **Peringatan otomatis:** sheet hijau dilewati, kolom ditebak, tidak ada produk terbaca, atau ≥20% produk perlu validasi.
- **Alamat sel bermasalah** untuk setiap produk VALIDASI DATA (mis. `CC38 Harga jual Tokopedia kosong`, `EM137 Harga jual Shopee = #N/A`, atau lokasi SKU dobel).
- Ditampilkan setelah upload, di peringatan bawah ringkasan, dan di tab **Mapping & histori**, termasuk file Excel laporan (ringkasan sheet, produk validasi data, komponen dilewati).
- **Tidak ada baris yang hilang diam-diam:** produk yang punya HPP/harga/margin tetapi SKU kosong dicatat sebagai `(TANPA SKU) <sheet> baris <n>` dengan status SKU kosong; baris pemisah yang hanya berisi 0 diabaikan; sel berisi rumus tanpa hasil tersimpan ditandai "rumus belum dihitung".
- **Tab hijau = 92D050** (sama dengan program asli). Tab berwarna hijau lain tidak diproses, tetapi dilaporkan sebagai peringatan agar tidak terlewat.
- **Mode paket bundling:** sheet yang namanya mengandung PAKET atau BUNDLING dibaca per blok (dipisah baris kosong). Baris pertama tiap blok = produk paket yang dianalisis; baris di bawahnya = isi paket (dicatat, tidak dihitung sebagai produk). Paket tanpa SKU tampil sebagai SKU kosong.
- **Paket bertanda merah tidak dipakai:** di sheet paket, blok yang baris judulnya (sel SKU atau nama) berhuruf merah dilewati beserta isinya, dan dicatat sebagai `[PAKET MERAH - tidak dipakai]` di daftar laporan. Hanya paket berhuruf hitam yang dianalisis.
- **SKU dobel di dalam satu master (semua master):** per marketplace dipilih satu baris dengan prioritas: data valid > L/R tidak minus > margin paling sehat (L/R ÷ harga) > baris paling awal. Baris lain tetap tampil dengan status duplikat dan keterangan `SKU dobel; yang dipakai: <sheet> baris <n> (<alasan>)`. SKU penanda "JANGAN" atau berisi error Excel (`#N/A`) tidak pernah dipilih otomatis. Duplikat lintas master tetap ditahan.
- Sheet hijau tanpa harga jual sama sekali dilaporkan "tidak berisi harga jual" (bukan alasan teknis).
- Audit cakupan untuk pengembang: `python cek_cakupan.py MASTER.xlsx` membaca ulang Excel secara independen dan memastikan setiap baris berisi data di setiap sheet hijau tercatat.
- Database lama ter-upgrade otomatis (tabel `sheet_reports`, `component_rows`, kolom `items.detail`). Master lama perlu di-upload ulang untuk mendapatkan laporan.

## Kategori ADS Shopee (file terpisah per toko, opsional)
- Master: program membaca **KATEGORI ADS** dan **ADS %** tiap marketplace (judul `ADS` 10 kolom sebelum L/R; ADS % di sebelah kanannya), serta salinan tabel **14. KATEGORI ADS** yang tersimpan di dalam master (ADS-<kategori> → %). Tabel dari semua master digabung; upload master terbaru memperbarui tabel. Tabel juga bisa di-upload langsung bila ada kategori baru.
- File KPI ADS di-upload per toko (Shopee 1 / 2 / 5; ditebak dari nama file `SHP_01`, `SHOPEE_05`, dll). Hanya sheet **bertab hijau 92D050** (aturan sama dengan master) yang berjudul `KATEGORI ADS` + `TARGET ROAS` yang dibaca; kolom SKU = `SKU MASTER` terdekat di kiri `KATEGORI ADS`, atau `SKU ADS` bila tidak ada. Sheet bernama NONAKTIF / JEDA dilewati. Baris tanpa SKU atau tanpa kategori/ROAS dilewati.
- **ADS % baru diambil dari tabel KATEGORI ADS** berdasarkan kategori di file (sama dengan rumus master), bukan dari TARGET ROAS.
- Hanya Shopee, hanya SKU yang ada di file: `L/R dipakai = L/R master + harga jual × (ADS % master − ADS % baru)`. SKU lain memakai L/R master apa adanya. Tokopedia tidak berubah.
- Per toko dipakai file terbaru. SKU di beberapa toko / beberapa kategori → **ADS % terbesar** (harga Shopee di master hanya satu). Kolom KATEGORI ADS PER TOKO menunjukkan nilai tiap toko.
- Kategori yang tidak ada di tabel, atau ADS % master belum terbaca (snapshot lama) → SKU ditahan sebagai validasi data.
- Upload ulang file toko yang sama: ringkasan SKU baru / berubah / hilang; SKU hilang memunculkan peringatan. Tab Validasi data: daftar SKU di file ADS yang tidak ditemukan di master terpilih.
- Tanpa file kategori ADS, hasil identik dengan versi sebelumnya (diuji di semua master contoh).

## File Excel hasil (dengan rumus)
- Kolom kuning **KOMISI USULAN (%)** bisa diubah langsung di Excel (0-100). Kolom **KOMISI SARAN SISTEM (%)** menyimpan usulan asli sebagai pembanding.
- Kolom biru berisi rumus dan ikut berubah: margin sebelum affiliate, perubahan komisi, biaya komisi, sisa margin, selisih, porsi affiliate, rasio, **STATUS SETELAH DIUBAH** (NAIK/TETAP/TURUNKAN) dan **CEK MARGIN** (AMAN / TERLALU DEKAT / DI BAWAH MARGIN MINIMUM / RUGI).
- Sheet **RINGKASAN**: jumlah per status dan per cek margin, total biaya komisi, total sisa margin; semuanya rumus.
- Sheet **PANDUAN**: jarak aman (x komisi) dan margin minimum yang dipakai rumus; boleh diubah dan semua sheet ikut menyesuaikan.
- Baris yang datanya bermasalah (validasi bukan OK) tetap berupa angka biasa tanpa rumus.

## Acuan komisi V6.0: kolom ADS (bukan AFF)
- **KOMISI AWAL / ADS (%)** dibaca dari **ADS %** master, **BIAYA ADS AWAL (RP)** dari nominal ADS (judul `ADS` 10 kolom sebelum L/R; ADS % di sebelah kanannya).
- **Margin sebelum komisi = L/R + nominal ADS.** Data kolom AFF tidak dipakai dalam hitungan (kolom AFF hanya dipakai untuk memastikan posisi kolom master terbaca benar).
- Validasi memakai ADS: `ADS % kosong`, `ADS Rp kosong`, `ADS Rp tidak sama dengan harga x ADS %`, dengan alamat sel ADS yang perlu dicek.
- SKU Shopee di file kategori ADS: komisi awal ikut ADS % kategori baru; margin sebelum komisi tetap L/R + ADS master.
- Versi pembaca `6.0-acuan-ads`: semua master perlu di-upload ulang sekali.

## Aturan komisi V5.8 (komisi minimum 2%)
- Mode baru **EKSTREM** (default): sisa margin boleh sama dengan komisi (jarak aman 1x). Mode Agresif 1,25x / Seimbang 1,5x / Konservatif 2x tetap ada.
- **Komisi paling kecil 2%** di semua mode; tidak ada lagi usulan 1%.
- Bila batas aman produk di bawah 2%, komisi tetap diberi 2% selama **rugi per unit tidak lebih dari batas rugi (bawaan 1,5% harga jual, bisa diubah di sidebar)**; alasannya ditulis jelas (masih untung / impas / rugi Rp... dalam batas). Lebih dari itu produk **REVIEW NONAKTIF**.
- File Excel: kolom CEK MARGIN punya label **RUGI KECIL (DALAM BATAS)**; batas rugi ada di sheet PANDUAN dan bisa diubah.
- Angka 2% dan 0,5% ada di `engine.py` (`MIN_PCT`, `LOSS_TOLERANCE_PCT`).

## Tampilan (V5.7 "Bengkel Presisi")
- Latar abu baja terang, panel putih, sidebar grafit gelap seperti panel kendali; aksen kuning safety untuk tombol utama dan tab aktif.
- Warna status: Naik teal, Tetap abu, Turunkan amber, Review nonaktif merah, Validasi data abu muda.
- Huruf Archivo (versi lebar untuk judul dan angka besar). Diatur di `.streamlit/config.toml` dan blok CSS di `app.py`; tidak memengaruhi logika.

## Performa

- Koneksi Postgres (Neon) dipakai ulang antar-klik dan antar-proses upload; koneksi baru hanya dibuat bila koneksi lama terputus (dicek bila menganggur > 60 detik). Perintah persiapan tabel dikirim sekali per proses, dalam satu kali kirim.
- Upload master yang isinya sama dengan snapshot terakhir dilewati tanpa membaca ulang file.
- Tabel KATEGORI ADS dari master hanya ditulis bila ada kategori/persen yang berubah.
- Pembaca Excel hanya mengambil kolom yang dipakai (jalur cepat), bukan seluruh isi sheet.
- Data ke Postgres dikirim sekaligus dengan COPY; analisis di-cache dan hanya dihitung ulang bila data, kebijakan, atau file kategori ADS berubah.
- Tabel besar ditampilkan per halaman; file download dibuat saat tombol diklik.
- Hasil sinkron ditampilkan sebagai satu baris ringkasan + satu tabel rincian yang bisa dibuka; satu file yang gagal tidak menghentikan file lain.

## Desain
Tema gelap indigo dengan aksen spektrum cyan–iris–magenta, font Unbounded + Manrope, panel "Spektrum rekomendasi", tab segmented control.

File: `app.py`, `engine.py`, `requirements.txt` (menambah `psycopg`), `README.md`, `test_v53.py`, dan `.streamlit/config.toml` (tema warna & font).

# V5.2 · Elegant Hybrid UI Refresh

Desain baru: header premium navy-slate, sidebar dark, konten terang, aksen teal-biru, KPI cards, tab compact, tabel fokus keterbacaan. **Engine tidak berubah dari V5.1** dan kelipatan komisi tetap 1 poin persentase.

Tidak ada dependensi UI baru. Cukup ganti file `app.py` di GitHub dengan versi ini untuk update desain; file lain disertakan agar paket lengkap. Jangan upload file XLSX, SQLite, atau rahasia.

# INPERTEK AFFILIATE COMMISSION OPTIMIZER V5.2

## Multi-master + kelengkapan fitur V3

- Upload banyak master, identitas dan perubahan masing-masing master terpisah. Nama file harus sama saat memperbarui snapshot.
- Hanya sheet hijau, dengan validasi mapping. Sheet tidak cocok dilewati.
- Analisis lengkap, detail SKU dan rumus, penjelasan kolom, validasi, histori per master, ekspor Excel dan CSV.
- Mode agresif / seimbang / konservatif. Peluang khusus opsional tidak otomatis masuk ekspor. Batas kenaikan opsional.
- **Komisi USULAN SELALU kelipatan 1 poin persentase** (1%, 2%, 3%, dst). Persentase awal tetap dibaca apa adanya.
- Perlindungan margin normal: margin baru >= komisi baru; minimum margin; dan margin baru tidak negatif.
- Master asli read-only. No Supabase. SQLite sementara dan upload master di Streamlit Cloud akan diproses di server; selalu cadangkan ekspor.
- Tidak ada upload langsung marketplace; keluaran belum template resmi dan harus direview.

## Deploy

Replace app.py, engine.py, requirements.txt, README.md and .gitignore in the GitHub repository; jangan upload master, SQLite, atau data internal. Branch main, main file app.py.

## Test

`python -m pip install -r requirements.txt`
`python -m streamlit run app.py`
`python test_v51.py` (memerlukan lima master contoh pada /mnt/data di lingkungan pengembangan).

## Catatan

Migrasi SQLite V5 lama tidak otomatis terjadi apabila file database hilang pada cloud. Nama DB V5 tetap optimizer_v5.sqlite agar kompatibel selama database sebelumnya masih tersedia.
