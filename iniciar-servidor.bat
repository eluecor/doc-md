@echo off
title DocxMD Studio - Servidor Local
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0server.ps1" -Port 8090
pause
