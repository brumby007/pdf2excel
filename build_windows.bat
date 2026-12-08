@echo off
rem Windows build entry: double-click this file
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0packaging\build_windows.ps1" %*
pause
