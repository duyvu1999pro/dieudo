@echo off
cd /d "%~dp0"
echo Dang chay chuyen_nxt.py...
python chuyen_nxt.py
if %errorlevel% neq 0 (
    echo LOI: chuyen_nxt.py that bai!
    pause
    exit /b 1
)
echo.
echo Dang chay dien_nhap_homnay.py...
python dien_nhap_homnay.py
if %errorlevel% neq 0 (
    echo LOI: dien_nhap_homnay.py that bai!
    pause
    exit /b 1
)
echo.
echo Dang chay doi_chieu_tonkho.py...
python doi_chieu_tonkho.py
if %errorlevel% neq 0 (
    echo LOI: doi_chieu_tonkho.py that bai!
    pause
    exit /b 1
)
echo.
echo HOAN THANH ca 3 file.
pause
