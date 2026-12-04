@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem Abre a interface completa com os botoes em rose metalico.
python -c "import pdfplumber, docx, tkinter" 2>nul
if errorlevel 1 (
    echo Faltam componentes do Python. Rode uma vez:  pip install -r requirements.txt
    pause
    exit /b 1
)
start "" pythonw interface.py --metalico %*
