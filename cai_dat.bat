@echo off
rem Cai moi truong cho phan mem dieu do xe. Chay 1 lan tren moi may, chay lai khong sao:
rem thu gi da co dung thi bo qua. Thu vien nam rieng trong .venv, khong dung toi Python khac tren may.
setlocal
cd /d "%~dp0"
set "VPY=%~dp0.venv\Scripts\python.exe"
rem Doi phien ban thu vien o day. solver_lib chi chay voi Python 3.14 nen giu 3.14.
set "PKGS=numpy==2.5.4 scipy==1.18.1 openpyxl==3.1.5 lxml==6.1.3"
set "CHECK_PY=import sys; sys.exit(0 if sys.version_info[:2] == (3, 14) and sys.maxsize > 2**32 else 1)"
set "CHECK_LIB=import sys, importlib.metadata as m, numpy, scipy.optimize, openpyxl, lxml.etree; sys.exit(0 if all(m.version(a.split('==')[0]) == a.split('==')[1] for a in sys.argv[1:]) else 1)"
set "CHECK_SAT=import sys, numpy; sys.path.insert(0, 'solver_lib'); from ortools.sat.python import cp_model as c; m = c.CpModel(); x = m.new_int_var(0, 5, 'x'); m.maximize(x); s = c.CpSolver(); s.solve(m); sys.exit(0 if s.value(x) == 5 else 1)"

echo ===== CAI MOI TRUONG DIEU DO XE =====
echo.
echo [1/3] Python 3.14 va moi truong rieng .venv
set "VENV_OK="
if exist "%VPY%" "%VPY%" -c "%CHECK_PY%" >nul 2>&1 && set "VENV_OK=1"
if defined VENV_OK echo       Da co, bo qua.

rem Luot 1: tim Python 3.14 co san, khong thay thi cai. Luot 2: tim lai sau khi cai.
set "BASEPY="
if not defined VENV_OK for %%N in (1 2) do (
    for /f "delims=" %%P in ('py -3.14 -c "import sys; print(sys.executable)" 2^>nul') do if not defined BASEPY if exist "%%P" set "BASEPY=%%P"
    for %%P in ("%LocalAppData%\Programs\Python\Python314\python.exe" "%LocalAppData%\Python\pythoncore-3.14-64\python.exe" "%ProgramFiles%\Python314\python.exe") do if not defined BASEPY if exist "%%~P" set "BASEPY=%%~P"
    if not defined BASEPY if %%N==1 (
        echo       May chua co Python 3.14, dang cai bang winget...
        winget install -e --id Python.Python.3.14 --source winget
    )
)
if not defined VENV_OK if not defined BASEPY (
    echo.
    echo LOI: khong cai duoc Python 3.14 tu dong.
    echo Hay tai Python 3.14 ban Windows 64-bit tai https://www.python.org/downloads/
    echo cai xong thi bam dup lai file cai_dat.bat nay.
    pause
    exit /b 1
)
if not defined VENV_OK (
    echo       Dung Python: %BASEPY%
    echo       Dang tao .venv...
    "%BASEPY%" -m venv --clear "%~dp0.venv"
)
"%VPY%" -c "%CHECK_PY%" >nul 2>&1
if errorlevel 1 (
    echo.
    echo LOI: khong tao duoc moi truong .venv bang Python 3.14 ban 64-bit.
    pause
    exit /b 1
)

echo [2/3] Thu vien: %PKGS%
"%VPY%" -B -c "%CHECK_LIB%" %PKGS% >nul 2>&1
if errorlevel 1 (
    echo       Dang tai va cai, can co mang...
    "%VPY%" -m pip install --disable-pip-version-check %PKGS%
) else (
    echo       Da co du, bo qua.
)
"%VPY%" -B -c "%CHECK_LIB%" %PKGS% >nul 2>&1
if errorlevel 1 (
    echo.
    echo LOI: chua cai du thu vien. Kiem tra mang roi bam dup lai cai_dat.bat.
    pause
    exit /b 1
)

echo [3/3] Bo giai CP-SAT trong solver_lib
"%VPY%" -B -c "%CHECK_SAT%" >nul 2>&1
if errorlevel 1 (
    echo       Chua chay duoc, thuong do thieu Visual C++. Dang cai bang winget...
    winget install -e --id Microsoft.VCRedist.2015+.x64 --source winget
)
"%VPY%" -B -c "%CHECK_SAT%" >nul 2>&1
if errorlevel 1 (
    echo.
    echo CANH BAO: CP-SAT van chua chay duoc. Phan mem van xep xe duoc nhung bo qua buoc can bang ngay.
    echo Kiem tra thu muc solver_lib co du khong, khoi dong lai may roi bam dup lai cai_dat.bat.
    pause
    exit /b 2
)
echo       Chay tot.
echo.
echo ===== DA SAN SANG. Bam dup dieudo.bat de xep xe. =====
pause
exit /b 0
