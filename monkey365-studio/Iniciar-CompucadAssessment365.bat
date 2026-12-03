@echo off
chcp 65001 >nul
title Compucad Assessment 365
cd /d "%~dp0"

echo =============================================================
echo   Iniciando Compucad Assessment 365 en http://localhost:3650
echo   Deja esta ventana abierta mientras usas la plataforma.
echo =============================================================
echo.

start "" "http://localhost:3650"
node server.js
pause
