@echo off
title Fairview Contract App - close this window to stop
cd /d "%~dp0contract-app"
python app.py
if errorlevel 1 pause
