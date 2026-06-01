@echo off
REM === ICD Converter Launcher (encoding-safe) ===
cd /d "%~dp0"

REM --- Create output folder ---
if not exist "output" mkdir "output"

REM --- Log file for readable output ---
set LOGFILE=output\run_log.txt
echo ICD Converter Log > "%LOGFILE%"
echo %date% %time% >> "%LOGFILE%"
echo. >> "%LOGFILE%"

REM --- Find Python ---
set PY=
if exist "C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe" (
    set PY=C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe
)

if "%PY%"=="" (
    where python >nul 2>&1
    if %ERRORLEVEL% EQU 0 set PY=python
)

if "%PY%"=="" (
    echo Python not found!
    echo Install Python 3.7+ first.
    echo pip install python-docx openpyxl
    pause
    exit /b 1
)

echo Python: %PY%
echo Python: %PY% >> "%LOGFILE%"

REM --- Run converter (output to both screen and log) ---
"%PY%" convert_icd.py "origional\origional ICD.docx" "example\422sub-example.xlsx" "output\ICD_output.xlsx" >> "%LOGFILE%" 2>&1

REM --- Show result ---
if %ERRORLEVEL% EQU 0 (
    echo.
    echo ==============================
    echo SUCCESS!
    echo Output: output\ICD_output.xlsx
    echo Log:    output\run_log.txt
    echo ==============================
) else (
    echo.
    echo ==============================
    echo FAILED! Error code: %ERRORLEVEL%
    echo See log: output\run_log.txt
    echo ==============================
)

pause
