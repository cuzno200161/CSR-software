@echo off
setlocal enabledelayedexpansion

cd /d "%~dp0"

if not defined PYTHON set PYTHON=python
if not defined VENV_DIR set VENV_DIR=.venv

if not exist "%VENV_DIR%\Scripts\activate.bat" (
  "%PYTHON%" -m venv "%VENV_DIR%"
)

call "%VENV_DIR%\Scripts\activate.bat"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

pyinstaller --noconfirm CSR-G-Opt.spec

echo.
echo Build complete: dist\CSR-G-Opt.exe
echo.
endlocal
