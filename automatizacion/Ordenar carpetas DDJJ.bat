@echo off
chcp 65001 >nul
cd /d "%~dp0"
"%LOCALAPPDATA%\EstudioCJG\venv\Scripts\python.exe" ordenar_carpetas_ddjj.py %*
pause
