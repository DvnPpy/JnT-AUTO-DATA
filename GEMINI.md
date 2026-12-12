# GEMINI.md — Aturan Pengembangan & Rilis JnT Auto Data

## 1. Identitas & Lokasi Proyek
- **Nama Aplikasi:** JnT Auto Data
- **Executable Utama:** `JnT Auto Data.exe` (standalone 1 file Windows, tanpa browser & tanpa folder data wajib)
- **Repositori GitHub:** `https://github.com/DvnPpy/JnT-AUTO-DATA.git` (branch `main`)
- **Konfigurasi User:** `%APPDATA%\JnTAutoData\config.json`
- **Data Uji Lokal (RAHASIA — JANGAN PERNAH DI-COMMIT/PUSH KE GITHUB):**
  - `..\DATA RAW`
  - `..\DATA HASIL`

## 2. Gaya Kerja Wajib — Selalu Sesi Tanya Jawab ABCD
- Setiap kali user meminta fitur baru, perubahan logika bisnis, atau update besar, **SELALU mulai dengan sesi tanya jawab pilihan ganda (ABCD)** terlebih dahulu sebelum menulis kode.
- Gunakan Bahasa Indonesia yang ringkas dan jelas.

## 3. Prinsip Teknis Wajib JnT Auto Data
- **1 Paket Siap Klik:** Desktop GUI Windows standalone `JnT Auto Data.exe`, ringan (~12 MB) tanpa dependensi eksternal.
- **Drag & Drop Aman (`source/win_dnd.py`):** Wajib memakai pola `queue.Queue()` + poller Tkinter. **JANGAN PERNAH** memanggil method Tkinter/Tcl (`widget.after`, dll.) dari dalam callback `_wndproc` Win32 agar tidak crash GIL (`PyEval_RestoreThread`).
- **Auto-Installer Pendukung:** Pertahankan `source/setup_dan_jalankan.bat` untuk cek/install Python & library pendukung otomatis via CMD serta rebuild `.exe`.
- **Alur Lengkap 2 Tahap:**
  1. Tahap 1: Scan awal (Drag & Drop multi-kolom/1 kolom + Paste), filter cerdas noise, deduplikasi, Copy Batch per 500 (Scan Sampai) & per 200 (Monitoring Delivery).
  2. Tahap 2: Gabung banyak file raw `Monitor Delivery` + `Monitor Sampai` (auto-deteksi header), normalisasi `No. Waybill` jadi Teks (`@`) agar bebas `#N/A`, deduplikasi ambil data terbaru, dan export Excel 4 sheet (`FIX DATA`, `SCAN SAMPAI`, `RINGKASAN`, `LOG ANOMALI`).
- **Rumus Aktif Excel:**
  - `SCAN SAMPAI`: `=IFERROR(INDEX('SCAN SAMPAI'!$B:$B,MATCH(A2,'SCAN SAMPAI'!$A:$A,0)),"")`
  - `STUCK`: `=IF(G2="","",(TODAY()+1)-INT(G2))`
  - `KETERANGAN`: dinamis sesuai ambang batas di Tab Pengaturan (default `<=2 Aman`, `3-4 Perhatian`, `>=5 STUCK`, kosong `Belum Scan Sampai`).

## 4. Checklist Wajib Setiap Update / Rilis Baru (Auto-Update GitHub)
Setiap kali selesai melakukan perubahan pada aplikasi **JnT Auto Data**:
1. **Naikkan versi** `APP_VERSION` di `source/version.py` (semver: `1.0.x` untuk perbaikan/fitur kecil, `1.x.0` untuk fitur besar).
2. **Rebuild `JnT Auto Data.exe`** via PyInstaller (`--onefile --windowed --name "JnT Auto Data"`, exclude `pandas`, `numpy`, `scipy`, `matplotlib`, `PIL`, `pytest`).
3. **Perbarui `version.json`** dengan `version` baru, `release_date`, `notes` perubahan, dan checksum **`sha256` aktual** dari `JnT Auto Data.exe`.
4. **Jalankan verifikasi:** engine Tahap 1 & Tahap 2, Drag & Drop `WM_DROPFILES`, auto-updater SHA-256, dan smoke-test `JnT Auto Data.exe`.
5. **Commit, buat git tag `vX.Y.Z`, dan `git push origin main --tags`** ke GitHub agar semua PC pengguna langsung otomatis mengunduh & menimpa aplikasi ke versi terbaru saat dibuka.
6. **Privasi:** Pastikan tidak ada file `.xlsx` data pelanggan yang ikut ter-commit.
