@echo off
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 ( py -3 tag_helper.py %* & goto :end )
where python >nul 2>nul
if %errorlevel%==0 ( python tag_helper.py %* & goto :end )
echo Python 3 was not found. Install it from https://www.python.org/downloads/ (tick "Add python.exe to PATH"), then run this file again.
:end
pause
