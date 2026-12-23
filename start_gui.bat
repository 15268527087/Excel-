@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"

set "CHECK_ONLY="
if /i "%~1"=="--check" set "CHECK_ONLY=1"
set "GUI_PYTHON="
set "PYTHONPATH=%~dp0src;%PYTHONPATH%"

if defined EXCEL_EXTRACT_GUI_PYTHON call :try_candidate "%EXCEL_EXTRACT_GUI_PYTHON%"
if defined GUI_PYTHON goto :ready

call :try_candidate "%CD%\.venv\Scripts\pythonw.exe"
if defined GUI_PYTHON goto :ready
call :try_candidate "%CD%\.venv\Scripts\python.exe"
if defined GUI_PYTHON goto :ready

set "CONDA_PYTHON="
where conda >nul 2>nul
if not errorlevel 1 (
    for /f "usebackq delims=" %%P in (`conda run -n excel-extract python -c "import sys; print(sys.executable)" 2^>nul`) do set "CONDA_PYTHON=%%P"
)
if defined CONDA_PYTHON (
    set "CONDA_PYTHONW=!CONDA_PYTHON:python.exe=pythonw.exe!"
    if exist "!CONDA_PYTHONW!" call :try_candidate "!CONDA_PYTHONW!"
    if not defined GUI_PYTHON call :try_candidate "!CONDA_PYTHON!"
)
if defined GUI_PYTHON goto :ready

for /f "usebackq delims=" %%P in (`where pythonw 2^>nul`) do call :try_candidate "%%P"
if defined GUI_PYTHON goto :ready
for /f "usebackq delims=" %%P in (`where python 2^>nul`) do call :try_candidate "%%P"
if defined GUI_PYTHON goto :ready

echo 未找到可用的 Python 环境或依赖。
echo 请先按 README 安装项目，例如：
echo   conda env create -f environment.yml --solver=classic
echo   conda activate excel-extract
echo   python -m pip install -e . --no-deps --no-build-isolation
if not defined CHECK_ONLY pause
exit /b 1

:ready
if defined CHECK_ONLY (
    echo 启动器检查通过：!GUI_PYTHON!
    exit /b 0
)
start "" "!GUI_PYTHON!" -m excel_column_extractor.gui
if errorlevel 1 (
    echo 启动失败：!GUI_PYTHON!
    pause
    exit /b 1
)
exit /b 0

:try_candidate
if defined GUI_PYTHON exit /b 0
if "%~1"=="" exit /b 1
if not exist "%~1" exit /b 1
"%~1" -c "import excel_column_extractor.gui" >nul 2>nul
if errorlevel 1 exit /b 1
set "GUI_PYTHON=%~1"
exit /b 0
