@echo off
chcp 65001 >nul
title Instalar solidworks-mcp-br
cd /d "%~dp0"
echo.
echo  Conectar o Claude ao SolidWorks
echo  ================================
echo.
if not exist "%~dp0server.py" goto naoextraido
if not exist "%~dp0swh.py" goto naoextraido

set "PY="
py -3 -c "import sys; sys.exit(sys.version_info < (3,10))" >nul 2>nul && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(sys.version_info < (3,10))" >nul 2>nul && set "PY=python"
if not defined PY goto sempython

echo [1/3] Preparando o ambiente...
if not exist ".venv\Scripts\python.exe" %PY% -m venv .venv
if not exist ".venv\Scripts\python.exe" goto erro

echo [2/3] Instalando as dependencias (precisa de internet, pode levar alguns minutos)...
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 goto erro

echo [3/3] Registrando no Claude...
".venv\Scripts\python.exe" registrar.py
if errorlevel 1 goto erro

echo.
echo  Pronto! Abra o SolidWorks, depois abra o Claude e pergunte:
echo  "Verifique a conexao com o SolidWorks. Qual e a versao?"
echo.
echo  Nao mova nem apague esta pasta: o Claude usa os arquivos daqui.
echo.
pause
exit /b 0

:naoextraido
echo  Extraia o arquivo ZIP primeiro: botao direito nele, Extrair tudo.
echo  Depois, rode o INSTALAR.bat de dentro da pasta extraida.
echo.
pause
exit /b 1

:sempython
echo  Nao encontrei o Python 3.10 ou mais novo.
echo  1. Baixe em https://www.python.org/downloads/
echo  2. Na instalacao, marque a opcao "Add python.exe to PATH"
echo  3. Rode este INSTALAR.bat de novo
echo.
pause
exit /b 1

:erro
echo.
echo  A instalacao nao terminou. Copie a mensagem acima e cole no Claude,
echo  ou abra uma issue na pagina do projeto.
echo.
pause
exit /b 1
