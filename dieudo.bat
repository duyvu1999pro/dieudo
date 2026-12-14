@echo off
cd /d "%~dp0"
rem Uu tien moi truong .venv do cai_dat.bat tao; chua co thi dung Python san tren may nhu truoc.
set "PY=%~dp0.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" -c "import openpyxl, scipy" >nul 2>&1
if errorlevel 1 (
    echo LOI: may nay chua co moi truong de chay.
    echo Hay bam dup file cai_dat.bat mot lan, xong roi chay lai file nay.
    pause
    exit /b 1
)

echo ===== Buoc 1: Loc nhu cau =====
"%PY%" loc_nhu_cau.py

echo.
echo ===== Buoc 2: Sap xep xe =====
"%PY%" sx.py

echo.
echo ===== Hoan thanh ca 2 buoc =====
pause
