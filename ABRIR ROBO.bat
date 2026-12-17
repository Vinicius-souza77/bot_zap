@echo off
rem Sem acentos neste arquivo: o Windows se perde com eles. O menu fica no menu.py.
title Robo do WhatsApp
cd /d "%~dp0"

python -c "import sys,importlib.util as u; sys.exit(any(u.find_spec(m) is None for m in ('pandas','openpyxl','pyautogui','PIL','win32gui','uiautomation','dotenv')))"
if not errorlevel 1 goto abrir

echo Primeira vez neste computador. Instalando o que falta, aguarde...
python -m pip install -r requirements.txt
if not errorlevel 1 goto abrir
echo.
echo Nao deu para instalar. Confira a internet e se o Python esta instalado.
pause
exit /b 1

:abrir
python menu.py
if errorlevel 1 pause
