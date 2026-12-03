@echo off
setlocal EnableExtensions
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

set "REPO_ZIP=https://github.com/lenovolquser15-ai/hw09cio/archive/refs/heads/main.zip"

echo ============================================================
echo   hw09cio - Авторешатель задания 14 (LibreOffice Calc / Excel)
echo ============================================================
echo.

set "PY_EXE="
set "PY_FLAG="

py -3 --version >nul 2>&1
if not errorlevel 1 (
    set "PY_EXE=py"
    set "PY_FLAG=-3"
)

if not defined PY_EXE (
    python --version >nul 2>&1
    if not errorlevel 1 (
        set "PY_EXE=python"
    )
)

if not defined PY_EXE (
    python3 --version >nul 2>&1
    if not errorlevel 1 (
        set "PY_EXE=python3"
    )
)

if not defined PY_EXE (
    for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
        if exist "%%~D\python.exe" set "PY_EXE=%%~D\python.exe"
    )
)

if not defined PY_EXE (
    for /d %%D in ("C:\Python3*") do (
        if exist "%%~D\python.exe" set "PY_EXE=%%~D\python.exe"
    )
)

if not defined PY_EXE (
    echo [ОШИБКА] Python 3 не найден на этом компьютере.
    echo Установите Python 3 с https://www.python.org/downloads/ и повторите запуск.
    echo.
    pause
    exit /b 1
)

echo [1/2] Скачивание и установка через pip install...
"%PY_EXE%" %PY_FLAG% -m pip install --upgrade --no-cache-dir "%REPO_ZIP%"
if errorlevel 1 (
    echo.
    echo [ВНИМАНИЕ] Не удалось обновить пакет из GitHub. Проверяю локальную установку...
    "%PY_EXE%" %PY_FLAG% -m hw09cio --version >nul 2>&1
    if errorlevel 1 (
        echo [ОШИБКА] Пакет hw09cio не установлен и нет доступа к интернету/pip.
        echo.
        pause
        exit /b 1
    )
)

echo.
echo [2/2] Запуск решения задания 14...
if "%~1"=="" (
    "%PY_EXE%" %PY_FLAG% -m hw09cio
) else (
    "%PY_EXE%" %PY_FLAG% -m hw09cio %*
)

set "EXIT_CODE=%ERRORLEVEL%"
echo.
pause
exit /b %EXIT_CODE%
