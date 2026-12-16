@echo off
rem Double-click to start the CY Testing Agent. Runs on this computer only
rem (localhost) -- nobody else can reach it. Close this window to stop it.
rem
rem It works however Python was installed: from python.org with or without
rem "Add python.exe to PATH" ticked, from the Microsoft Store, for one user or
rem for everyone -- and offers to install Python when there is none. It is the
rem same whether it opens in Command Prompt or PowerShell.
rem
rem Written with "goto" instead of ( ... ) blocks on purpose: Windows reads a
rem ")" in a folder name -- e.g. a re-download unzipped as "...vir6t2 (1)" or
rem "C:\Program Files (x86)" -- as the end of a block, and the window then
rem closes before showing anything.
setlocal
title CY Testing Agent
cd /d "%~dp0"

rem It must sit in the unzipped project folder. Opened from inside the ZIP
rem (Windows lets you browse into one), it is copied alone to a temp folder
rem and cannot find the app.
if not exist "cy_testing_app.py" goto :not_unzipped
if not exist "requirements.txt" goto :not_unzipped

set "TRIED_INSTALL="

:find_python
echo Looking for Python...
set "PY="
set "PYOK="
set "OLDPY="

rem 1. Python's own launcher: python.org installs it even when "Add to PATH"
rem    was not ticked.
set PY=py -3
call :check_py
if defined PYOK goto :have_python

rem 2. python / python3 on the PATH. The Microsoft Store placeholder (which
rem    only opens the Store) fails the check and is skipped.
set PY=python
call :check_py
if defined PYOK goto :have_python
set PY=python3
call :check_py
if defined PYOK goto :have_python

rem 3. The usual install folders, newest last (so the newest is kept).
set "PY="
for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%D\python.exe" set PY="%%D\python.exe"
if defined PY call :check_py
if defined PYOK goto :have_python
set "PY="
for /d %%D in ("%ProgramFiles%\Python3*") do if exist "%%D\python.exe" set PY="%%D\python.exe"
if defined PY call :check_py
if defined PYOK goto :have_python
set "PY="
for /d %%D in ("%ProgramFiles%\Python\Python3*") do if exist "%%D\python.exe" set PY="%%D\python.exe"
if defined PY call :check_py
if defined PYOK goto :have_python
set "PY="
for /d %%D in ("%SystemDrive%\Python3*") do if exist "%%D\python.exe" set PY="%%D\python.exe"
if defined PY call :check_py
if defined PYOK goto :have_python
goto :no_python

:have_python
echo Using Python: %PY%
%PY% -c "import sys; print('Python version:', sys.version.split()[0])"

rem pip is part of Python, but some installs leave it out.
%PY% -m pip --version >nul 2>nul
if errorlevel 1 %PY% -m ensurepip --upgrade

rem Install what the app needs when it is missing -- checked by actually
rem loading it, not trusted from a note file -- or when an update changed the
rem list (".installed" keeps a copy of the list last installed).
set "NEED="
fc /b requirements.txt ".installed" >nul 2>nul
if errorlevel 1 set NEED=1
%PY% -c "import streamlit, openpyxl, anthropic, pydantic, pdfplumber, pypdfium2, pycel, reportlab, olefile, rank_bm25, PIL" >nul 2>nul
if errorlevel 1 set NEED=1
if not defined NEED goto :start

echo.
echo Installing what the app needs - this can take a few minutes...
%PY% -m pip install --disable-pip-version-check -r requirements.txt
if not errorlevel 1 goto :installed

rem Not allowed to install for everyone (no admin rights): install for this
rem user only.
echo.
echo Trying again for your user account only...
%PY% -m pip install --disable-pip-version-check --user -r requirements.txt
if not errorlevel 1 goto :installed

rem Company networks often inspect web traffic with their own certificate:
rem Windows trusts it, Python does not. This uses Windows' certificate store
rem (it does NOT turn certificate checking off).
echo.
echo Trying again with Windows' own certificates (needed on some company networks)...
%PY% -m pip install --disable-pip-version-check --user --use-feature=truststore -r requirements.txt
if not errorlevel 1 goto :installed

rem Last resort: everything except the optional local OCR package, which has
rem no download for some Python versions. The app works without it (screenshots
rem are then shown whole instead of boxed word by word).
echo.
echo Trying again without the optional OCR add-on...
findstr /v /i "rapidocr" requirements.txt > "%TEMP%\cy_requirements_core.txt"
%PY% -m pip install --disable-pip-version-check --user --use-feature=truststore -r "%TEMP%\cy_requirements_core.txt"
if errorlevel 1 %PY% -m pip install --disable-pip-version-check --user -r "%TEMP%\cy_requirements_core.txt"
if errorlevel 1 goto :install_failed

:installed
%PY% -c "import streamlit, openpyxl, anthropic, pydantic" >nul 2>nul
if errorlevel 1 goto :install_failed
copy /y requirements.txt ".installed" >nul
echo Installed.

:start
echo.
echo Starting the CY Testing Agent - your browser will open in a moment.
echo Keep this window open while you use it. Close it to stop the app.
echo If the browser does not open, copy the "Local URL" shown below into it.
echo.
%PY% -m streamlit run cy_testing_app.py --server.address localhost --browser.gatherUsageStats false
echo.
echo The app has stopped. If that was unexpected, the reason is in the messages above.
pause
exit /b 0


rem --- Is %PY% a working Python 3.11 or newer? Sets PYOK, or OLDPY if older.
:check_py
set "PYOK="
%PY% -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 3)" >nul 2>nul
if errorlevel 4 goto :eof
if errorlevel 3 set OLDPY=%PY%
if errorlevel 1 goto :eof
set "PYOK=1"
goto :eof


:no_python
echo.
if defined OLDPY echo Found Python %OLDPY%, but it is older than 3.11 - the app needs 3.11 or newer.
if not defined OLDPY echo Python 3.11 or newer was not found on this computer.
if defined TRIED_INSTALL goto :no_python_manual
where winget >nul 2>nul
if errorlevel 1 goto :no_python_manual
echo.
choice /c YN /m "Install Python 3.12 now, for your account only"
if errorlevel 2 goto :no_python_manual
set TRIED_INSTALL=1
winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
echo.
echo Looking for the newly installed Python...
goto :find_python

:no_python_manual
echo.
echo Please install Python 3.12 from https://www.python.org/downloads/
echo   - On the first screen, tick "Add python.exe to PATH".
echo   - If installing is blocked on this laptop, ask IT to install Python 3.12.
echo Then close this window and double-click this file again.
pause
exit /b 1

:not_unzipped
echo This launcher cannot find the app next to it.
echo.
echo It must be run from the UNZIPPED project folder:
echo   1. Right-click the downloaded ZIP and choose "Extract All...", then Extract.
echo   2. Open the extracted folder - it should contain cy_testing_app.py,
echo      requirements.txt and an "agent" folder.
echo   3. Double-click "Start CY Testing Agent.bat" in that folder.
echo.
echo This window is running from:
cd
pause
exit /b 1

:install_failed
echo.
echo Installing what the app needs failed - see the messages above.
echo Common causes on a company laptop:
echo   - "SSL", "certificate" or "proxy" errors: the network blocks the download.
echo     IT needs to allow pypi.org and files.pythonhosted.org.
echo   - "Access is denied": ask IT to run this file once, or to install the packages.
echo Send the last lines above to whoever supports this tool.
pause
exit /b 1
