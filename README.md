# JnT Auto Data (v1.2.1)

Aplikasi desktop Windows (standalone `.exe`, tanpa browser & tanpa folder data wajib) untuk otomatisasi pembersihan scan awal, pemecahan batch per 500/200, serta penggabungan & validasi file raw **Monitor Delivery** dan **Monitor Sampai** menjadi laporan Excel multi-sheet siap pakai — lengkap dengan **Auto-Update otomatis dari GitHub**.

## Fitur Utama

1. **Tahap 1 — Scan Awal, Multi-Sheet Ceklis & Filter Resi Baru (Per 1.000 / 500 / 200)**
   - Mendukung **Drag & Drop** file Excel/CSV (multi-kolom maupun 1 kolom), **pemilihan multi-sheet dengan sistem ceklis**, dan **Paste langsung** dari Excel/scanner.
   - **Pembanding `DATA FIKS` Sudah Ada:** pilih sheet pembanding dari file yang sama (misal `DATA FIKS`) atau file Excel terpisah agar resi yang sudah ditarik otomatis dilewati, sehingga Batch Copy fokus hanya berisi **resi baru yang belum ditarik** (tersedia toggle jika ingin melihat semua resi).
   - Unpivot otomatis (aman untuk kolom tanpa header di baris 1), normalisasi resi ke format teks, deduplikasi lintas sheet, dan filter cerdas salah scan/noise.
   - Tombol **Copy Batch** sekali klik untuk cek **Status Ter-update (per 1.000)**, **Scan Sampai (per 500)**, dan **Monitoring Delivery (per 200)**, plus opsi preview & export Excel daftar batch (tersedia juga tombol Copy Batch per 1.000 langsung di Tab 2 dari hasil `FIX DATA`).

2. **Tahap 2 — Gabung & Validasi Raw (`FIX DATA`) + Mode Gabung `DATA FIKS` Lama**
   - **Drag & Drop** banyak file Excel sekaligus atau langsung 1 folder — otomatis mendeteksi file `Monitor Delivery` vs `Monitor Sampai`.
   - **2 Mode Output dengan `DATA FIKS` Lama:** pilih **Gabung `DATA FIKS` Lama + Baru** (seluruh keterangan manual lama seperti `TOLAK RETUR` / `TIDAK/BELUM RETUR` tetap utuh tidak tertimpa, sementara `SCAN SAMPAI` kosong tetap dilengkapi) atau **Export Hanya Data Baru** (siap copy-paste ke Excel lama).
   - Normalisasi seluruh `No. Waybill` ke **Teks murni (`@`)** sehingga mencegah error `#N/A` akibat beda tipe angka vs teks, serta deduplikasi file raw tumpang tindih mengambil data terbaru.

3. **Tahap 3 — Pemilahan Status Ter-update (DP Scan / Station Scan + FIX DATA)**
   - **Drag & Drop** file `Pencarian Status Ter-update` (mendukung header gabungan 2 baris) dan otomatis mencocokkan dengan `FIX DATA` (dari hasil Tahap 2, `DATA FIKS` aktif, atau file Excel pilihan khusus).
   - Filter multi-ceklis berdasarkan **Station Scan (DP Scan)**, **Jenis Scan**, **Alasan Paket Bermasalah**, dan **Keterangan FIX DATA**, lengkap dengan urutan sortir & pencarian cepat.
   - 3 mode output Excel: **1 Sheet sesuai filter**, **Pisah Sheet per Station Scan** (`PATIH_RUMBIH`, `SMQ_GATEWAY`, dll.), atau **Pisah Sheet per Keterangan FIX DATA** — selalu dilengkapi sheet **`RINGKASAN`** cross-tab + tombol **Copy Resi Hasil Filter**.

4. **Preview Langsung di Excel (`👁 Preview Langsung di Excel`)**
   - Tersedia di Tahap 1, Tahap 2, Tahap 3, dan Ringkasan: 1 klik langsung membuat file sementara di `%TEMP%\JnTAutoData_preview` dan membukanya di Microsoft Excel tanpa dialog Save As.

5. **Tahap 4 — Ringkasan & Log Anomali**
   - Dashboard KPI di layar aplikasi (Total FIX DATA, Aman, Perhatian, STUCK, Belum Scan Sampai, Total COD, jumlah Sprinter).
   - Breakdown per **Alasan Paket Bermasalah**, per **Sprinter Delivery**, **Log Anomali** (dapat difilter per kategori), dan tombol **Copy Ringkasan Laporan** siap tempel ke WhatsApp.

4. **Output Excel Multi-Sheet (`.xlsx`) dengan Rumus Aktif**
   - 4 sheet rapi ber-styling & filter otomatis: **`FIX DATA`**, **`SCAN SAMPAI`**, **`RINGKASAN`**, dan **`LOG ANOMALI`**.
   - Rumus aktif di `FIX DATA` (otomatis update harian saat dibuka di Excel):
     - `SCAN SAMPAI`: `=IFERROR(INDEX('SCAN SAMPAI'!$B:$B,MATCH(A2,'SCAN SAMPAI'!$A:$A,0)),"")`
     - `STUCK`: `=IF(G2="","",(TODAY()+1)-INT(G2))`
     - `KETERANGAN`: `=IF(G2="","Belum Scan Sampai",IF(H2<=2,"Aman",IF(H2<=4,"Perhatian","STUCK")))`
   - Dilengkapi *Conditional Formatting* otomatis untuk status `Aman`, `Perhatian`, `STUCK`, dan `Belum Scan Sampai`.

5. **Pengaturan Dinamis & Auto-Update GitHub**
   - Setiap kali **`JnT Auto Data.exe`** dibuka, aplikasi otomatis mengecek versi terbaru di GitHub (`version.json` di branch `main` maupun GitHub Releases).
   - Jika tersedia versi lebih baru, aplikasi **otomatis mengunduh `.exe` terbaru, memverifikasi checksum SHA-256 & header Windows PE, menimpa aplikasi lama secara aman, lalu membuka ulang aplikasi versi baru secara otomatis**.
   - Jika sedang offline, aplikasi tetap berjalan normal tanpa error mengganggu.
   - Pengaturan ambang batas hari `STUCK`, ukuran batch (`500`/`200`), prefix resi, serta toggle auto-update tersimpan di `%APPDATA%\JnTAutoData\config.json`.

## Cara Rilis Update Baru (Contoh ke v1.0.1 / v1.1.0)

1. Ubah `APP_VERSION` di `source/version.py` (misal `"1.0.1"`).
2. Jalankan `source/setup_dan_jalankan.bat` lalu pilih **`[2]`** — script otomatis rebuild `JnT Auto Data.exe` dan memperbarui `version.json` beserta checksum `sha256` barunya.
3. Push ke GitHub (`git add . && git commit -m "Release v1.0.1" && git push`). Semua PC yang membuka `JnT Auto Data.exe` versi lama akan otomatis ter-update!

## Cara Penggunaan

### Cara Tercepat (1 Klik — Tanpa Install)
Jalankan langsung **`JnT Auto Data.exe`** (tidak membutuhkan Python atau dependensi tambahan).

### Menjalankan / Rebuild dari Source Code
Jalankan **`source/setup_dan_jalankan.bat`**:
- Otomatis memeriksa & memasang Python (`winget`) serta library pendukung (`openpyxl`, `PyInstaller`) jika belum terpasang.
- Pilih `[1]` untuk menjalankan aplikasi dari source, atau `[2]` untuk membangun ulang `JnT Auto Data.exe`.

## Struktur Proyek

```text
├── JnT Auto Data.exe          # Aplikasi standalone Windows (1 file siap klik)
├── README.md
├── .gitignore
└── source/
    ├── main.py                # Entry point
    ├── app_gui.py             # Antarmuka desktop Tkinter/TTK
    ├── data_engine.py         # Engine validasi, deduplikasi, batching & export Excel
    ├── win_dnd.py             # Native Win32 Drag & Drop (queue-safe)
    ├── config_manager.py      # Manajemen konfigurasi %APPDATA%
    ├── requirements.txt
    └── setup_dan_jalankan.bat # Auto-installer pendukung & builder via CMD
```
