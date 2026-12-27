@echo off
rem Startet das Akku-Tool ohne Konsolenfenster
rem Aus dem Internet geladene Dateien freigeben (sonst blockiert Windows sie ggf.)
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath '%~dp0' -File | Unblock-File" >nul 2>&1
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0AkkuTool.ps1"
