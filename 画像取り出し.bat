@echo off
setlocal
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
  where python >nul 2>nul && set "PY=python"
)
if not defined PY (
  echo Python was not found. Install it from https://www.python.org/downloads/
  pause
  exit /b 1
)

%PY% -c "import pymupdf" >nul 2>nul
if errorlevel 1 (
  echo Installing pymupdf...
  %PY% -m pip install --disable-pip-version-check pymupdf
)

rem PDF / pptx / xlsx / docx をこのファイルにドラッグ&ドロップ（複数可）
%PY% "%~dp0extract_images.py" %*
echo.
pause
