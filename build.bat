@echo off
REM Genera dist\AutoDialPro.exe (portable, un solo archivo, no requiere Python para usarse).
REM Solo para compilar:  python -m venv .venv  &&  .venv\Scripts\pip install "numpy<2" sounddevice openpyxl keyboard pyautogui pyinstaller
cd /d "%~dp0"
set PY=.venv\Scripts\python.exe
%PY% -m PyInstaller --noconfirm --onefile --noconsole --name adp_event --distpath helper --workpath hw --specpath hw adp_event.py
%PY% -m PyInstaller --noconfirm --clean --onefile --windowed --name AutoDialPro ^
  --exclude-module matplotlib --exclude-module scipy --exclude-module pandas --exclude-module IPython ^
  --collect-binaries sounddevice --hidden-import sounddevice ^
  --add-binary "helper\adp_event.exe;." autodialpro.py
echo.
echo Listo: dist\AutoDialPro.exe
pause
