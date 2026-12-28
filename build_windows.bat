@echo off
REM Genera dist\RPA_NY_STORE.exe en esta PC (requiere Python 3.10+).
cd /d "%~dp0"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller pillow
python datos_exe.py
python -m PyInstaller --noconfirm --onefile --windowed --name RPA_NY_STORE --collect-all selenium --icon assets/icono.ico --version-file datos_exe.txt --add-data "assets;assets" app.py
echo.
echo Listo: dist\RPA_NY_STORE.exe
pause
