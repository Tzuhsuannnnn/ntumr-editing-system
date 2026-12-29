@echo off
rem Keep this file ASCII-only with CRLF line endings.
rem Chinese messages live in the windows_messages folder (UTF-8).
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
title NTUMR

pushd "%~dp0"
if errorlevel 1 goto not_extracted
if not exist "app.py" goto not_extracted
if not exist "requirements.txt" goto not_extracted
if not exist "windows_messages\no_python.txt" goto not_extracted

set "PYTHONUTF8=1"
set "PYTHONHOME="
set "PYTHONPATH="
set "VPY=.venv\Scripts\python.exe"
set "MARK=.venv\installed-requirements.txt"
set "PYCMD="

rem --- Reuse the existing environment when it still works ---
if not exist "%VPY%" goto find_python
"%VPY%" -c "import sys,sysconfig;sys.exit(0 if (3,11)<=sys.version_info[:2]<=(3,14) and sysconfig.get_platform()=='win-amd64' else 1)" >nul 2>nul || goto find_python
fc /b "requirements.txt" "%MARK%" >nul 2>nul && goto run_app
goto install

:find_python
call :try_python py -3.13
call :try_python py -3.14
call :try_python py -3.12
call :try_python py -3.11
call :try_python python
if not defined PYCMD goto no_python

type "windows_messages\first_run.txt"
%PYCMD% -m venv --clear .venv
if errorlevel 1 goto install_failed

:install
type "windows_messages\installing.txt"
"%VPY%" -m pip install --disable-pip-version-check --only-binary=:all: -r requirements.txt
if errorlevel 1 goto install_failed
copy /y "requirements.txt" "%MARK%" >nul

:run_app
type "windows_messages\running.txt"
"%VPY%" -m streamlit run app.py --server.address 127.0.0.1 --server.headless false --server.showEmailPrompt false --server.fileWatcherType none --browser.gatherUsageStats false
if errorlevel 1 goto run_failed
goto finish

:no_python
type "windows_messages\no_python.txt"
start "" notepad.exe "windows_messages\no_python.txt"
goto wait_and_finish

:install_failed
type "windows_messages\install_failed.txt"
goto wait_and_finish

:run_failed
type "windows_messages\run_failed.txt"
goto wait_and_finish

:not_extracted
echo.
echo Program files not found. Please EXTRACT the whole ZIP file first,
echo then run this file again from the extracted folder.
echo.

:wait_and_finish
pause

:finish
popd
endlocal
exit /b

rem --- Remember the first command that is 64-bit Python 3.11 to 3.14 ---
:try_python
if defined PYCMD exit /b 0
%* -c "import sys,sysconfig;sys.exit(0 if (3,11)<=sys.version_info[:2]<=(3,14) and sysconfig.get_platform()=='win-amd64' else 1)" >nul 2>nul && set "PYCMD=%*"
exit /b 0
