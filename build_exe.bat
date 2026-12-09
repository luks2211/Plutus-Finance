@echo off
setlocal
cd /d "%~dp0"
if errorlevel 1 goto :build_failed

if exist ".venv\Scripts\python.exe" goto :use_venv
where py >nul 2>&1
if not errorlevel 1 goto :use_py
where python >nul 2>&1
if errorlevel 1 goto :no_python
set "PYTHON=python"
goto :python_ready

:use_venv
set "PYTHON=%~dp0.venv\Scripts\python.exe"
goto :python_ready

:use_py
set "PYTHON=py -3"

:python_ready
set "INSTALLER_BUILT=0"
echo [1/3] Installing required packages...
%PYTHON% -m pip install -r requirements.txt
if errorlevel 1 goto :build_failed

echo [2/3] Building the portable application...
%PYTHON% -m PyInstaller --noconfirm --clean SmartAccounting.spec
if errorlevel 1 goto :build_failed

echo [3/3] Building the Windows installer...
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" goto :build_installer_x86
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" goto :build_installer
echo Inno Setup 6 was not found. The portable EXE is ready; install Inno Setup to create the installer.
goto :success

:build_installer_x86
"%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" installer.iss
if errorlevel 1 goto :build_failed
set "INSTALLER_BUILT=1"
goto :success

:build_installer
"%ProgramFiles%\Inno Setup 6\ISCC.exe" installer.iss
if errorlevel 1 goto :build_failed
set "INSTALLER_BUILT=1"

:success
echo.
echo Build complete.
echo   Portable application: dist\SmartAccounting.exe
if "%INSTALLER_BUILT%"=="1" echo   Windows installer: installer\SmartAccountingSetup.exe
pause
exit /b 0

:no_python
echo Python 3 was not found. Install Python 3.9 or newer and enable the Python launcher or PATH entry.
goto :build_failed

:build_failed
echo.
echo Build failed. Review the error above and try again.
pause
exit /b 1
