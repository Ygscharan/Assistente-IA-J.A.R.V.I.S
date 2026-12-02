@echo off
title J.A.R.V.I.S. - Assistente Local de Arquivo
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0jarvis.ps1"
if errorlevel 1 pause