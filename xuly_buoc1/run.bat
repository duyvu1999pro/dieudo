@echo off
cd /d "%~dp0"
rem Uu tien moi truong .venv do cai_dat.bat tao; chua co thi dung Python san tren may nhu truoc.
set "PY=%~dp0..\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" -c "import openpyxl, lxml.etree" >nul 2>&1
if errorlevel 1 (
    echo LOI: may nay chua co moi truong de chay.
    echo Hay bam dup file cai_dat.bat o thu muc ngoai mot lan, xong roi chay lai file nay.
    pause
    exit /b 1
)
echo Dang chay chuyen_nxt.py...
"%PY%" chuyen_nxt.py
if %errorlevel% neq 0 (
    echo LOI: chuyen_nxt.py that bai!
    pause
    exit /b 1
)
echo.
echo Dang chay dien_nhap_homnay.py...
"%PY%" dien_nhap_homnay.py
if %errorlevel% neq 0 (
    echo LOI: dien_nhap_homnay.py that bai!
    pause
    exit /b 1
)
echo.
echo Dang chay doi_chieu_tonkho.py...
"%PY%" doi_chieu_tonkho.py
if %errorlevel% neq 0 (
    echo LOI: doi_chieu_tonkho.py that bai!
    pause
    exit /b 1
)
echo.
echo HOAN THANH ca 3 file.
pause
