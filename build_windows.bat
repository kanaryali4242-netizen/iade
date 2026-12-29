@echo off
setlocal
cd /d "%~dp0"
echo KDV IADE ASISTANI - Windows uygulama olusturma
where py >nul 2>nul
if errorlevel 1 (
  echo Python Launcher bulunamadi. Python 3.11 veya ustunu kurun.
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" py -3 -m venv .venv
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
if errorlevel 1 goto failed
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto failed
python -m PyInstaller --noconfirm --clean --windowed --onedir --name "KDV_IADE_ASISTANI" --collect-all openpyxl main.py
if errorlevel 1 goto failed
echo.
echo Uygulama hazir: dist\KDV_IADE_ASISTANI\KDV_IADE_ASISTANI.exe
echo Kullanici verileri Windows LOCALAPPDATA klasorunde saklanir.
pause
exit /b 0
:failed
echo.
echo Derleme basarisiz. Yukaridaki hata mesajini kontrol edin.
pause
exit /b 1
