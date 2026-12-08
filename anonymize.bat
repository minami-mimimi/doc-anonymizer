@echo off
setlocal
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

rem ---- find Python ----
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
  where python >nul 2>nul && set "PY=python"
)
if not defined PY (
  echo Python was not found. Install it from https://www.python.org/downloads/
  echo  ^(check "Add python.exe to PATH" during install^)
  pause
  exit /b 1
)

rem ---- install libraries on first run ----
%PY% -c "import pymupdf, PIL" >nul 2>nul
if errorlevel 1 (
  echo Installing required libraries ^(pymupdf, pillow^)...
  %PY% -m pip install --disable-pip-version-check pymupdf pillow
  if errorlevel 1 (
    echo Failed to install libraries.
    pause
    exit /b 1
  )
)

rem ---- first run: create replace_list.txt from the example ----
if not exist "%~dp0replace_list.txt" (
  copy "%~dp0replace_list.example.txt" "%~dp0replace_list.txt" >nul
  echo replace_list.txt was created from the example.
  echo Edit it ^(names, team names, etc.^) and run again.
  pause
  exit /b 0
)

rem ---- run: drag and drop a folder onto this file, or double-click ----
%PY% "%~dp0anonymize.py" %*
echo.
pause
