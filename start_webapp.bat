@echo off
title Haul Road Gradient Analysis Web App
cd /d "%~dp0"
echo Starting Haul Road Gradient Analysis Web App...
start "" http://127.0.0.1:5050
python app.py
pause
