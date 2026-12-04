@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem Modo antigo, sem interface: escolhe os PDFs e gera direto.
python gerar_plano.py %*
if errorlevel 1 pause
