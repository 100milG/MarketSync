@echo off
setlocal
cd /d "%~dp0"
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --windowed --name "Satyen Stock Updater" ^
  --add-data "data\Satyen Share Prediction data updated 6th Juky 2026.xlsx;." ^
  --exclude-module torch ^
  --exclude-module tensorflow ^
  --exclude-module matplotlib ^
  --exclude-module IPython ^
  --exclude-module scipy ^
  --exclude-module numba ^
  --exclude-module llvmlite ^
  --exclude-module pyarrow ^
  --exclude-module sympy ^
  StockUpdaterApp.py
if errorlevel 1 goto :end

echo.
echo Build complete. EXE location:
echo dist\Satyen Stock Updater\Satyen Stock Updater.exe
:end
pause
