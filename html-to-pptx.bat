@echo off
setlocal

set "SCRIPT=%~dp0html-to-pptx.py"

where python >nul 2>&1
if %errorlevel% equ 0 (
  set "PYTHON=python"
) else (
  echo Python not found in PATH.
  echo Please install Python 3.8+ and add it to PATH.
  pause
  exit /b 1
)

echo HTML to PPTX Converter
echo.
if not "%~1"=="" (
  set "INPUT_HTML=%~1"
) else (
  set /p INPUT_HTML=Input HTML path:
)

if "%INPUT_HTML%"=="" (
  echo Input HTML path is required.
  pause
  exit /b 1
)

if not exist "%INPUT_HTML%" (
  echo Input HTML not found:
  echo %INPUT_HTML%
  pause
  exit /b 1
)

for %%I in ("%INPUT_HTML%") do (
  set "INPUT_DIR=%%~dpI"
  set "INPUT_NAME=%%~nI"
)

set "OUTPUT_PPTX=%INPUT_DIR%%INPUT_NAME%.pptx"

echo.
echo Input:  %INPUT_HTML%
echo Output: %OUTPUT_PPTX%
echo.
"%PYTHON%" -u "%SCRIPT%" "%INPUT_HTML%" -o "%OUTPUT_PPTX%"
if errorlevel 1 (
  echo.
  echo Generation failed.
  pause
  exit /b 1
)

echo.
echo Done.
pause
