@echo off
REM Genera dist\ConsultaEkuatia.exe en esta PC (requiere Python 3.10+).
cd /d "%~dp0"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed --name ConsultaEkuatia --collect-all selenium app.py
echo.
echo Listo: dist\ConsultaEkuatia.exe
pause
