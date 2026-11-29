@echo off
title PoultryHealth Intelligence Server
color 0A
echo =====================================================================
echo           POULTRYHEALTH INTELLIGENCE - FULL STACK LAUNCHER
echo =====================================================================
echo Starting FastAPI Backend (Port 8000)...
echo Starting Vite Frontend Client (Port 3000)...
echo Starting Public Internet Tunnel...
echo =====================================================================
cd /d "%~dp0"
python run_all.py
pause
