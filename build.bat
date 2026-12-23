@echo off
cd /d "%~dp0"
python araclar\ikon_uret.py
python -m PyInstaller --noconfirm --clean --onefile --windowed --name HayatIdaresi ^
  --icon hayat.ico --add-data "arayuz.html;." --add-data "hayat.ico;." hayat.pyw
if errorlevel 1 exit /b 1
if not exist "Arkadasa gonder" mkdir "Arkadasa gonder"
copy /y "dist\HayatIdaresi.exe" "Arkadasa gonder\HayatIdaresi.exe"
echo Hazir: Arkadasa gonder\HayatIdaresi.exe
