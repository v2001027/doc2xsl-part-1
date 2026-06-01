@echo off
setlocal enabledelayedexpansion
REM ============================================================
REM  ICD Converter - Drag & Drop
REM  Drop .docx/.doc files onto this icon to convert to .xlsx
REM  Output: output\<same-name>.xlsx
REM ============================================================
cd /d "%~dp0"

REM --- No files dropped? Show usage ---
if "%~1"=="" (
    echo.
    echo   ========================================
    echo     ICD Converter - Drag ^& Drop Tool
    echo   ========================================
    echo     Usage:
    echo     Drag .docx files onto this icon
    echo     to auto-convert to .xlsx
    echo.
    echo     Output path: output\
    echo     Output name matches input name
    echo   ========================================
    echo.
    echo Press any key to exit...
    pause >nul
    exit /b 0
)

REM --- Create output dir ---
if not exist "output" mkdir "output"

REM --- Find Python ---
set PY=
if exist "C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe" (
    set "PY=C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe"
)
if "!PY!"=="" (
    for %%p in (python.exe) do set "PY=%%~$PATH:p"
)
if "!PY!"=="" (
    echo [ERROR] Python not found. Install Python 3.7+ and run: pip install python-docx openpyxl
    pause
    exit /b 1
)

REM --- Check convert_icd.py ---
if not exist "convert_icd.py" (
    echo [ERROR] convert_icd.py not found in %~dp0
    pause
    exit /b 1
)

REM --- Setup log ---
set LOGFILE=output\run_log.txt
echo ICD Converter Log > "%LOGFILE%"
echo %date% %time% >> "%LOGFILE%"
echo Python: !PY! >> "%LOGFILE%"
echo. >> "%LOGFILE%"

REM --- Process each dropped file ---
set COUNT=0
set FAIL=0

echo.
echo ========================================
echo   ICD Converter v2.2
echo ========================================
echo.
echo Python: !PY!
echo.

:LOOP
if "%~1"=="" goto DONE

set "INFILE=%~1"
set "INNAME=%~n1"
set "INEXT=%~x1"

echo ----------------------------------------
echo Input: %~nx1

REM --- Check extension ---
if /i "!INEXT!"==".docx" goto CONVERT
if /i "!INEXT!"==".doc" (
    echo [WARN] .doc is old format, trying anyway...
    goto CONVERT
)
echo [SKIP] Unsupported format: !INEXT!
shift
goto LOOP

:CONVERT
echo Converting...
"!PY!" convert_icd.py "!INFILE!" >> "!LOGFILE!" 2>&1

if !ERRORLEVEL! EQU 0 (
    echo [OK] --^> output\!INNAME!.xlsx
    set /a COUNT+=1
) else (
    echo [FAIL] Error code: !ERRORLEVEL!
    echo See log: !LOGFILE!
    set /a FAIL+=1
)

shift
goto LOOP

:DONE
echo ----------------------------------------
echo.
echo   Done: !COUNT! succeeded, !FAIL! failed
echo   Output dir: %~dp0output\
echo   Log: %~dp0output\run_log.txt
echo.
echo Press any key to exit...
pause >nul
endlocal
