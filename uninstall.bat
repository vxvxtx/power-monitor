@echo off
rem Power Monitor - uninstall
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\uninstall.ps1"
if errorlevel 1 pause
