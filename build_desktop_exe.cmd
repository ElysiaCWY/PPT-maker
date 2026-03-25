@echo off
setlocal enabledelayedexpansion

cd /d "%~dp0"

if not exist "desktop_app.py" (
  echo Build failed: desktop_app.py not found.
  exit /b 1
)

echo [1/4] Installing desktop build dependencies...
pip install -r requirements-desktop.txt
if %errorlevel% neq 0 (
  echo Build failed: dependency installation error.
  exit /b %errorlevel%
)

echo [2/4] Cleaning old build artifacts...
if exist build rd /s /q build
if exist dist rd /s /q dist

echo [3/4] Building desktop EXE with PyInstaller...
pyinstaller --noconfirm --onedir --windowed --name "PPTDesktopAssistant" --add-data "src;src" --collect-all PySide6 desktop_app.py
if %errorlevel% neq 0 (
  echo Build failed: pyinstaller error.
  exit /b %errorlevel%
)

echo [4/4] Build completed.
if exist build rd /s /q build
echo Output: dist\PPTDesktopAssistant\PPTDesktopAssistant.exe
echo Please run EXE from dist folder only.
exit /b 0
