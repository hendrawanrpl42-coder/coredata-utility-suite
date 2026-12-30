@echo off
setlocal
echo ============================================================
echo   BUILD STANDALONE EXE - DATA PROCESSING WORKSTATION v2.0
echo ============================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [ERR] Python tidak ditemukan di PATH. Install Python 3.10+ terlebih dahulu.
    pause
    exit /b 1
)

echo [1/4] Menginstal dependensi & PyInstaller...
python -m pip install --upgrade pip
pip install -r requirements.txt
pip install "pyinstaller>=6.10.0"
if errorlevel 1 goto :fail

echo.
echo [2/4] Menjalankan unit test...
python test_workstation.py
if errorlevel 1 goto :fail

echo.
echo [3/4] Mengompilasi DataWorkstation.exe...
pyinstaller ^
  --onefile ^
  --console ^
  --clean ^
  --noconfirm ^
  --name "DataWorkstation" ^
  --collect-all cryptography ^
  --collect-submodules openpyxl ^
  --hidden-import openpyxl.cell._writer ^
  --hidden-import _cffi_backend ^
  data_workstation.py
if errorlevel 1 goto :fail

echo.
echo [4/4] Memverifikasi EXE hasil build...
dist\DataWorkstation.exe --check
if errorlevel 1 goto :fail

echo.
echo [OK] Selesai! File tersedia di: dist\DataWorkstation.exe
pause
exit /b 0

:fail
echo.
echo [ERR] Proses build gagal. Periksa log error di atas.
pause
exit /b 1
