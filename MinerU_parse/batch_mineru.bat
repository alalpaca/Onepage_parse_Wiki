@echo off
REM ============================================================
REM 批量 MinerU 解析 - 使用指定 conda 环境运行
REM 
REM 用法1: 直接双击运行（使用 batch_mineru.py 中的 DEFAULT_CONFIG）
REM 用法2: 命令行传参:
REM   batch_mineru.bat -i "D:\docs\pdf_folder" -o "D:\output" --workers 2
REM ============================================================

set PYTHON_EXE=C:\Users\mtea\.conda\envs\mineru_backup\python.exe

echo [INFO] Python: %PYTHON_EXE%
echo [INFO] Script: %~dp0batch_mineru.py
echo.

"%PYTHON_EXE%" "%~dp0batch_mineru.py" %*

echo.
echo [INFO] 处理结束，按任意键退出...
pause >nul
