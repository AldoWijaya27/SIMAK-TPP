@echo off
setlocal

cd /d "%~dp0"

echo [1/4] Memeriksa instalasi Nuitka...
python -m nuitka --version >nul 2>&1
if errorlevel 1 (
    echo Nuitka belum terpasang. Install dengan: pip install -r requirements-build.txt
    exit /b 1
)

if exist "dist\SIMAK-TPP-nuitka" (
    echo Membersihkan folder build Nuitka lama...
    rmdir /s /q "dist\SIMAK-TPP-nuitka"
)

echo [2/4] Kompilasi native dengan Nuitka (hardening bytecode, docstrings, asserts)...
python -m nuitka ^
    --standalone ^
    --assume-yes-for-downloads ^
    --windows-console-mode=disable ^
    --windows-icon-from-ico="logo-pemprov.ico" ^
    --enable-plugin=tk-inter ^
    --python-flag=no_docstrings ^
    --python-flag=no_asserts ^
    --lto=yes ^
    --include-package=services ^
    --include-package=steps ^
    --include-package=customtkinter ^
    --include-package-data=customtkinter ^
    --include-package=tkinterdnd2 ^
    --include-package-data=tkinterdnd2 ^
    --include-package-data=certifi ^
    --include-data-dir="files=files" ^
    --nofollow-import-to=pytest,unittest,IPython,jupyter,matplotlib,scipy,cv2,tensorflow ^
    --output-dir="dist\SIMAK-TPP-nuitka" ^
    --output-filename="SIMAK-TPP.exe" ^
    --remove-output ^
    "main.py"

if errorlevel 1 (
    echo Build Nuitka gagal.
    exit /b 1
)

echo [3/4] Menyiapkan folder files dan browser Playwright Chromium...
if exist "dist\SIMAK-TPP-nuitka\main.dist\files" (
    echo Folder files sudah terbundel.
) else (
    xcopy "files" "dist\SIMAK-TPP-nuitka\main.dist\files\" /e /i /y >nul
)

set "PW_SRC=%LOCALAPPDATA%\ms-playwright\chromium-1243"
set "PW_DST=dist\SIMAK-TPP-nuitka\main.dist\playwright\driver\package\.local-browsers\chromium-1243"
if exist "%PW_SRC%" (
    if not exist "%PW_DST%" (
        echo Menyalin Chromium dari cache lokal ke build...
        xcopy "%PW_SRC%" "%PW_DST%\" /e /i /y >nul
        echo Browser Chromium berhasil disertakan ke paket build.
    ) else (
        echo Browser Chromium sudah ada di folder build.
    )
) else (
    echo Browser Chromium lokal tidak ditemukan, aplikasi akan menggunakan Chrome/Edge sistem.
)

echo [4/4] Selesai!
echo Hasil build native Nuitka: "%cd%\dist\SIMAK-TPP-nuitka\main.dist"
exit /b 0
