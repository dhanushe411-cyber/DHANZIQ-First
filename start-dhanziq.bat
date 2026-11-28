@echo off
title DHANZIQ Web Studio & Database Server
cd /d "%~dp0"
echo Starting DHANZIQ Local Server & Excel Database Engine...
start "" http://localhost:8080/index.html
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0server.ps1" -Port 8080
pause
