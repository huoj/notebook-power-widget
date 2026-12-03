@echo off
chcp 65001 >nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Report-Graphical.ps1" -Days 30 -Open
if errorlevel 1 pause