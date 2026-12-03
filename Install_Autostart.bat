@echo off
set "D=%~dp0"
set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY where python >nul 2>nul && set PY=python
if not defined PY (echo Python was not found on this PC. & pause & exit /b)
set "V=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\MillShiftLog.vbs"
> "%V%" echo CreateObject("WScript.Shell").Run "cmd /c cd /d ""%D%"" ^&^& %PY% build.py ^&^& %PY% server.py", 0, False
echo The sync server will now start automatically (hidden) when Windows starts.
echo To remove it, delete:  %V%
pause
