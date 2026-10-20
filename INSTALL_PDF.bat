@echo off
cd /d "%~dp0"
py -m pip install reportlab || python -m pip install reportlab
pause
