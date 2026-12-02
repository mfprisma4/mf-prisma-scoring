@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo [MF PRISMA] Falta configurar el entorno en esta carpeta.
  echo Abre PowerShell aqui y ejecuta:
  echo py -3.12 -m venv .venv
  echo .\.venv\Scripts\python.exe -m pip install -r requirements.txt
  pause
  exit /b 1
)
.venv\Scripts\python.exe -m streamlit run app.py
if errorlevel 1 pause
