@echo off
chcp 65001 >nul
title Power Widget - Workload Calibration
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Calibrate-Workloads.ps1" %*
echo.
echo ----------------------------------------
echo  Press any key to close this window.
pause >nul
