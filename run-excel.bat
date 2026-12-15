@echo off
REM Membuat ulang Excel dari data yang sudah terkumpul (checkpoint),
REM tanpa mengambil ulang data dari SERUNI.
cd /d %~dp0
if not exist .venv (
    echo Membuat virtual environment...
    python -m venv .venv
)
call .venv\Scripts\activate.bat
pip install -r requirements.txt
python scraper.py --excel
echo.
echo Selesai. Hasil ada di folder output\riwayat_pencairan.xlsx
pause
