@echo off
title Sistema de Movilidad Academica UPIICSA - IPN (Servidor Local)
echo ====================================================================
echo   SISTEMA DE MOVILIDAD ACADEMICA UPIICSA - IPN (PROTOTIPO LOCAL)
echo   Modalidades: PROMAI, PROMAN y PFL
echo   Abriendo http://127.0.0.1:8080 ...
echo ====================================================================
start "" "http://127.0.0.1:8080"
python "%~dp0server.py" 8080
pause
