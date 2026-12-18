@echo off
chcp 65001 >nul
title Servidor Conta (no cierres esta ventana)
cd /d "%~dp0"
echo Servidor de Conta: los datos se guardan en %~dp0DATOS\conta.sqlite
echo Abre la app en http://127.0.0.1:8787/  (o la web / Conta.exe: guardan tambien aqui)
start "" "http://127.0.0.1:8787/"
node servidor\conta-servidor.js
pause
