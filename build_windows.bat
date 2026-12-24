@echo off
REM Genera dist\ConsultaEkuatia.exe en esta PC (requiere Python 3.10+).
cd /d "%~dp0"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller pillow
python -m PyInstaller --noconfirm --onefile --windowed --name ConsultaEkuatia --collect-all selenium --icon assets/icono.png --add-data "assets;assets" app.py
echo.
echo Listo: dist\ConsultaEkuatia.exe
pause
