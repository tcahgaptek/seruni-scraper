@echo off
REM Menjalankan scraper SERUNI di Windows.
REM Syarat: Python 3.10+ terpasang dan ada di PATH.
cd /d %~dp0
if not exist .venv (
    echo Membuat virtual environment...
    python -m venv .venv
)
call .venv\Scripts\activate.bat
pip install -r requirements.txt
playwright install chromium
python scraper.py
echo.
echo Selesai. Hasil ada di folder output\riwayat_pencairan.xlsx
pause
