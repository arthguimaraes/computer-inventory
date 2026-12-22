@echo off
cls
title Inventario - nao feche esta janela
powershell.exe -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%~dp0data\Inventario.ps1"
if errorlevel 1 pause
