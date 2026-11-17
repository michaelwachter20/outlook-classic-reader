@echo off
rem Double-click this file to install Outlook Classic Reader into Project Analyzer (install.py says what it does).
rem It runs install.py in this console window, so its questions and the download's progress can be seen. It must keep
rem Windows (CRLF) line endings: .gitattributes says so. No parenthesized blocks: %errorlevel% inside one would be
rem read before the installer had run.

set "INSTALLER=%~dp0install.py"

where py.exe >nul 2>nul || goto nolauncher
py.exe -3 "%INSTALLER%" %*
exit /b %errorlevel%

:nolauncher
where python.exe >nul 2>nul || goto nopython
python.exe "%INSTALLER%" %*
exit /b %errorlevel%

:nopython
echo No Python was found. Install Python 3.12 from python.org, then double-click Install.bat again.
pause
exit /b 1
