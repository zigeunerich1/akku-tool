@echo off
rem Startet das Akku-Tool ohne Konsolenfenster
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0AkkuTool.ps1"
