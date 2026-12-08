@echo off
REM Neredeydi.exe olusturur (cikti: dist\Neredeydi.exe)
cd /d "%~dp0"
python -m pip install --upgrade pyinstaller -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --name Neredeydi --icon neredeydi.ico ^
  --add-data "neredeydi.ico;." --add-data "arayuz.html;." --hidden-import pypdf neredeydi.pyw
pause
