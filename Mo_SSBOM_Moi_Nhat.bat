@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
title KYOCERA SSBOM MANAGER - LIVE SOURCE CODE [DEV MODE]

echo ======================================================================
echo    KYOCERA SSBOM MANAGER - CHAY TRUC TIEP MA NGUON MOI NHAT
echo    Chay truc tiep code tu thu muc src - Khong can dong goi
echo ======================================================================
echo.

set PYTHONUTF8=1
set PYTHONPATH=%~dp0

rem 1. Kiem tra moi truong ao .venv hoac venv
if exist "%~dp0.venv\Scripts\python.exe" (
    echo [INFO] Phat hien moi truong ao .venv
    "%~dp0.venv\Scripts\python.exe" run_dev.py %*
    goto :check_error
)
if exist "%~dp0venv\Scripts\python.exe" (
    echo [INFO] Phat hien moi truong ao venv
    "%~dp0venv\Scripts\python.exe" run_dev.py %*
    goto :check_error
)

rem 2. Kiem tra Windows Python Launcher
py -c "import sys" >nul 2>nul
if %ERRORLEVEL% EQU 0 (
    echo [INFO] Dang khoi chay qua Windows Python Launcher: py
    py run_dev.py %*
    goto :check_error
)

rem 3. Kiem tra python trong PATH
python -c "import sys" >nul 2>nul
if %ERRORLEVEL% EQU 0 (
    echo [INFO] Dang khoi chay qua python trong PATH
    python run_dev.py %*
    goto :check_error
)

rem 4. Kiem tra cac duong dan Python tai AppData
if exist "%LocalAppData%\Programs\Python\Python313\python.exe" (
    echo [INFO] Dang khoi chay qua Python 3.13 tai AppData
    "%LocalAppData%\Programs\Python\Python313\python.exe" run_dev.py %*
    goto :check_error
)
if exist "%LocalAppData%\Programs\Python\Python312\python.exe" (
    echo [INFO] Dang khoi chay qua Python 3.12 tai AppData
    "%LocalAppData%\Programs\Python\Python312\python.exe" run_dev.py %*
    goto :check_error
)
if exist "%LocalAppData%\Programs\Python\Python311\python.exe" (
    echo [INFO] Dang khoi chay qua Python 3.11 tai AppData
    "%LocalAppData%\Programs\Python\Python311\python.exe" run_dev.py %*
    goto :check_error
)

rem 5. Kiem tra C:\Python
if exist "C:\Python313\python.exe" (
    echo [INFO] Dang khoi chay qua C:\Python313
    "C:\Python313\python.exe" run_dev.py %*
    goto :check_error
)
if exist "C:\Python312\python.exe" (
    echo [INFO] Dang khoi chay qua C:\Python312
    "C:\Python312\python.exe" run_dev.py %*
    goto :check_error
)

echo.
echo [LOI] Khong tim thay moi truong Python nao tren may tinh!
pause
goto :done

:check_error
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [CANH BAO] Chuong trinh ket thuc voi ma loi: %ERRORLEVEL%
    pause
)

:done
endlocal
