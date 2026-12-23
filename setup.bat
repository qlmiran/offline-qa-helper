@echo off
chcp 65001 >nul
echo Starting automatic setup for Portable QA Helper...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup.ps1"
pause
