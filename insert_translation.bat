@echo off
setlocal
chcp 65001 >nul

set "EXCEL_FILE=scenario_md"
set "SCENARIO_DIR=original\scenario"
set "OUTPUT_DIR=toptch2"

if not "%~1"=="" set "EXCEL_FILE=%~1"

if not exist "%EXCEL_FILE%" (
    echo [ERROR] Excel file not found: %EXCEL_FILE%
    echo Place scenario_all.xlsx near this batch file or drag-and-drop it.
    pause
    exit /b 1
)

if not exist "%SCENARIO_DIR%" (
    echo [ERROR] Scenario folder not found: %SCENARIO_DIR%
    pause
    exit /b 1
)

echo Excel:    %EXCEL_FILE%
echo Scenario: %SCENARIO_DIR%
echo Output:   %OUTPUT_DIR%
echo.
echo Processing...
echo.

python ks_excel_tool.py insert "%EXCEL_FILE%" "%SCENARIO_DIR%" "%OUTPUT_DIR%"

if errorlevel 1 (
    echo.
    echo [ERROR] An error occurred during insertion.
    echo.
    pause
    exit /b 1
)

echo.
echo [SUCCESS] Done! Files saved to: %OUTPUT_DIR%
echo.
py_fast.py toptch2
xp3-packer.exe toptch2 Patch2.xp3
pause
