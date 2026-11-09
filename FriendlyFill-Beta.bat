@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title FriendlyFill Beta

echo.
echo  FriendlyFill Beta
echo  -----------------

call :find_python
if not defined PYEXE (
  echo.
  echo Python 3.11 or newer was not found.
  echo Installing Python 3.12. This can take a minute...
  winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
  if errorlevel 1 winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
  call :find_python
)
if not defined PYEXE (
  echo.
  echo Python could not be installed automatically.
  echo Install Python 3.12 from https://www.python.org/downloads/
  echo Check "Add python.exe to PATH", then run FriendlyFill-Beta again.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo.
  echo Creating a local Python environment...
  "%PYEXE%" -m venv .venv
  if errorlevel 1 goto :failed
)

set "DO_INSTALL=1"
if exist ".venv\.requirements-stamp" (
  fc /b "requirements.txt" ".venv\.requirements-stamp" >nul 2>&1
  if not errorlevel 1 set "DO_INSTALL=0"
)
if "%DO_INSTALL%"=="1" (
  echo.
  echo Installing FriendlyFill packages...
  ".venv\Scripts\python.exe" -m pip install --upgrade pip
  if errorlevel 1 goto :failed
  ".venv\Scripts\python.exe" -m pip install -r "%~dp0requirements.txt"
  if errorlevel 1 goto :failed
  copy /y "requirements.txt" ".venv\.requirements-stamp" >nul
  echo.
  echo Packages installed.
) else (
  echo Packages are already installed.
)

if /I "%~1"=="setup" (
  echo.
  echo Setup finished.
  exit /b 0
)

echo.
echo Opening FriendlyFill...
".venv\Scripts\python.exe" "%~dp0app.py"
if errorlevel 1 goto :failed
exit /b 0

:failed
echo.
echo FriendlyFill could not start. Leave this window open and read the message above.
pause
exit /b 1

:find_python
set "PYEXE="
where py >nul 2>&1
if not errorlevel 1 (
  for /f "delims=" %%I in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do (
    "%%I" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 11) else 1)" >nul 2>&1
    if not errorlevel 1 (
      set "PYEXE=%%I"
      goto :eof
    )
  )
)
for %%D in (
  "%LocalAppData%\Programs\Python\Python312\python.exe"
  "%LocalAppData%\Programs\Python\Python313\python.exe"
  "%LocalAppData%\Programs\Python\Python311\python.exe"
  "%ProgramFiles%\Python312\python.exe"
  "%ProgramFiles%\Python313\python.exe"
  "%ProgramFiles%\Python311\python.exe"
) do (
  if not defined PYEXE if exist "%%~D" (
    "%%~D" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 11) else 1)" >nul 2>&1
    if not errorlevel 1 set "PYEXE=%%~D"
  )
)
goto :eof
