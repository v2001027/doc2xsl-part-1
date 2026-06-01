@echo off
setlocal enabledelayedexpansion
REM ============================================================
REM  ICD 转换器启动脚本
REM  拖拽 .docx 文件到图标，或命令行调用:
REM    run_convert_cn.bat <docx文件>
REM    run_convert_cn.bat <docx> <模板> <输出>
REM ============================================================
cd /d "%~dp0"

REM --- 无参数：显示用法 ---
if "%~1"=="" (
    echo.
    echo   ========================================
    echo     ICD 转换器 v2.2
    echo   ========================================
    echo     用法:
    echo     拖拽 .docx 文件到此图标自动转换
    echo     输出路径: output\  （与输入同名）
    echo.
    echo     或命令行:
    echo     run_convert_cn.bat ^<docx文件^>
    echo     run_convert_cn.bat ^<docx^> ^<模板^> ^<输出^>
    echo   ========================================
    echo.
    echo 按任意键退出...
    pause >nul
    exit /b 0
)

REM --- 创建输出目录 ---
if not exist "output" mkdir "output"

REM --- 日志文件 ---
set LOGFILE=output\run_log.txt
echo ICD 转换日志 > "!LOGFILE!"
echo %date% %time% >> "!LOGFILE!"
echo. >> "!LOGFILE!"

REM --- 查找 Python 解释器 ---
set PY=
if exist "C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe" (
    set "PY=C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe"
)
if "!PY!"=="" (
    for %%p in (python.exe) do set "PY=%%~$PATH:p"
)
if "!PY!"=="" (
    echo [错误] 未找到 Python 解释器
    echo 请安装 Python 3.7+ 并执行: pip install python-docx openpyxl
    pause
    exit /b 1
)

REM --- 检查 convert_icd.py ---
if not exist "convert_icd.py" (
    echo [错误] 未找到 convert_icd.py
    pause
    exit /b 1
)

echo Python: !PY!
echo Python: !PY! >> "!LOGFILE!"

REM --- 执行转换 ---
echo.
echo 正在转换 ICD 文档...

if "%~3"=="" (
    REM 拖拽模式：单参数，自动推导模板和输出
    echo 拖拽模式: %~nx1
    "!PY!" convert_icd.py "%~1" >> "!LOGFILE!" 2>&1
) else (
    REM 三参数模式
    echo 输入: %~nx1
    echo 输出: %~nx3
    "!PY!" convert_icd.py "%~1" "%~2" "%~3" >> "!LOGFILE!" 2>&1
)

REM --- 显示结果 ---
if !ERRORLEVEL! EQU 0 (
    echo.
    echo ==============================
    echo  转换成功！
    echo  输出目录: %~dp0output\
    echo  详细日志: !LOGFILE!
    echo ==============================
) else (
    echo.
    echo ==============================
    echo  转换失败！错误码: !ERRORLEVEL!
    echo  请查看日志: !LOGFILE!
    echo ==============================
)

echo.
echo 按任意键退出...
pause >nul
endlocal
