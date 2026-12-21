@echo off
cd /d "%~dp0"
".venv\Scripts\python.exe" meta_diaria.py
if errorlevel 1 pause
