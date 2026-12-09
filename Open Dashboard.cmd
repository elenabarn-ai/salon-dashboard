@echo off
cd /d "%~dp0"
python serve_dashboard.py
if errorlevel 1 pause
