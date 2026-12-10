@echo off
title Armando ListadoSenales.exe
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0armar_exe.ps1"
