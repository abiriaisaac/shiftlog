@echo off
cd /d "%~dp0"
set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY where python >nul 2>nul && set PY=python
if not defined PY (echo Python was not found on this PC. & pause & exit /b)
%PY% build.py || (pause & exit /b)
%PY% server.py
pause
