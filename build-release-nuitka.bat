@echo off
setlocal

cd /d "%~dp0"

echo [1/3] Memeriksa instalasi Nuitka...
python -m nuitka --version >nul 2>&1
if errorlevel 1 (
    echo Nuitka belum terpasang. Install dengan: pip install -r requirements-build.txt
    exit /b 1
)

if exist "dist\SIMAK-TPP-nuitka" (
    echo Membersihkan folder build Nuitka lama...
    rmdir /s /q "dist\SIMAK-TPP-nuitka"
)

echo [2/3] Kompilasi native dengan Nuitka (hardening + mode hemat memori)...
python -m nuitka ^
    --standalone ^
    --assume-yes-for-downloads ^
    --windows-console-mode=disable ^
    --windows-icon-from-ico="logo-pemprov.ico" ^
    --enable-plugin=tk-inter ^
    --python-flag=no_docstrings ^
    --python-flag=no_asserts ^
    --lto=no ^
    --low-memory ^
    --jobs=1 ^
    --include-package=services ^
    --include-package=steps ^
    --include-package=customtkinter ^
    --include-package=tkinterdnd2 ^
    --include-data-dir="files=files" ^
    --nofollow-import-to=playwright,pytest,unittest,IPython,jupyter,matplotlib,scipy,cv2,tensorflow,PIL.ImageQt,pandas.plotting,pandas.core._numba,tkinter.test ^
    --output-dir="dist\SIMAK-TPP-nuitka" ^
    --output-filename="SIMAK-TPP.exe" ^
    --remove-output ^
    "main.py"

if errorlevel 1 (
    echo Build Nuitka gagal.
    exit /b 1
)

echo [3/3] Selesai!
echo Hasil build native Nuitka: "%cd%\dist\SIMAK-TPP-nuitka\main.dist"
exit /b 0
