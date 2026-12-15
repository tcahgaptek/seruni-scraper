@echo off
REM Mode uji: hanya 2 dosen pertama, untuk memeriksa hasil sebelum jalan penuh.
cd /d %~dp0
if not exist .venv (
    echo Membuat virtual environment...
    python -m venv .venv
)
call .venv\Scripts\activate.bat
pip install -r requirements.txt
playwright install chromium
python scraper.py --uji 2
echo.
echo Selesai mode uji. Hasil ada di folder output\riwayat_pencairan.xlsx
pause
