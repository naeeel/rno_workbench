@echo off
cd /d "%~dp0"
python run_workbench.py
if errorlevel 1 pause
