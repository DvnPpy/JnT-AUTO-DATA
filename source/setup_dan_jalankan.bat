@echo off
setlocal enabledelayedexpansion
title JnT Auto Data - Auto Setup & Launcher
cd /d "%~dp0"

echo ============================================================
echo   JnT Auto Data - Auto Installer Pendukung & Launcher
echo ============================================================
echo.

:: 1. Cek apakah Python sudah terpasang
where python >nul 2>&1
if errorlevel 1 (
    echo [INFO] Python belum terpasang di komputer ini.
    echo [INFO] Mencoba download ^& pasang Python 3.11 otomatis via winget...
    where winget >nul 2>&1
    if errorlevel 1 (
        echo [ERROR] winget tidak tersedia. Silakan install Python 3.11 dari https://www.python.org/downloads/
        pause
        exit /b 1
    )
    winget install -e --id Python.Python.3.11 --accept-package-agreements --accept-source-agreements
    echo [INFO] Memuat ulang PATH...
    set "PATH=%LOCALAPPDATA%\Programs\Python\Python311;%LOCALAPPDATA%\Programs\Python\Python311\Scripts;C:\Program Files\Python311;C:\Program Files\Python311\Scripts;%PATH%"
)

python --version
if errorlevel 1 (
    echo [ERROR] Python masih belum terdeteksi. Tutup jendela ini lalu jalankan ulang.
    pause
    exit /b 1
)

:: 2. Cek & install otomatis openpyxl jika belum ada
python -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo [INFO] Mengunduh ^& memasang library pendukung: openpyxl...
    python -m pip install --upgrade pip
    python -m pip install openpyxl
)

echo.
echo Pilih aksi:
echo   [1] Jalankan Aplikasi JnT Auto Data sekarang
echo   [2] Build / Rebuild file tunggal JnT Auto Data.exe
echo.
set /p PILIH="Masukkan pilihan (1/2, tekan Enter untuk 1): "
if "%PILIH%"=="" set PILIH=1

if "%PILIH%"=="2" (
    python -c "import PyInstaller" >nul 2>&1
    if errorlevel 1 (
        echo [INFO] Mengunduh ^& memasang PyInstaller untuk build .exe...
        python -m pip install pyinstaller
    )
    echo [INFO] Membangun JnT Auto Data.exe standalone...
    python -m PyInstaller --noconfirm --onefile --windowed --name "JnT Auto Data" --distpath ".." --workpath "%TEMP%\jnt_auto_data_build" --specpath "%TEMP%\jnt_auto_data_build" --exclude-module pandas --exclude-module numpy --exclude-module scipy --exclude-module matplotlib --exclude-module PIL --exclude-module pytest main.py
    if errorlevel 1 (
        echo [ERROR] Gagal build EXE.
        pause
        exit /b 1
    )
    echo [INFO] Memperbarui version.json ^& checksum SHA-256 otomatis...
    python -c "import datetime, json, os; from version import APP_NAME, APP_VERSION, DEFAULT_EXE_URL; from updater import compute_sha256; exe=os.path.abspath(os.path.join('..', 'JnT Auto Data.exe')); vj=os.path.abspath(os.path.join('..', 'version.json')); old=json.load(open(vj, encoding='utf-8')) if os.path.exists(vj) else {}; data={'app_name': APP_NAME, 'version': APP_VERSION, 'release_date': datetime.date.today().isoformat(), 'download_url': DEFAULT_EXE_URL, 'sha256': compute_sha256(exe), 'notes': old.get('notes', f'Rilis versi v{APP_VERSION}')}; json.dump(data, open(vj, 'w', encoding='utf-8'), indent=2, ensure_ascii=False); print('version.json updated:', data['version'], data['sha256'][:16])"
    echo.
    echo [SUKSES] JnT Auto Data.exe berhasil dibuat di folder APLIKASI!
    pause
    exit /b 0
)

echo [INFO] Menjalankan JnT Auto Data...
start "" pythonw main.py
if errorlevel 1 (
    python main.py
)
exit /b 0
