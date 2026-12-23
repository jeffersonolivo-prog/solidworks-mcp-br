@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Nada instalado nesta pasta.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" registrar.py --remover
echo.
echo Agora voce pode apagar esta pasta.
pause
