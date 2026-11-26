@echo off
setlocal EnableExtensions
REM ============================================================
REM  Painel de atualizacao das importacoes (LATAM)
REM  Cada computador usa um ambiente Python proprio, guardado em
REM  %LOCALAPPDATA%\ImportacoesLATAM (fora do SharePoint).
REM  Na primeira vez ele e criado automaticamente.
REM ============================================================
cd /d "%~dp0"
set "PAINEL=.scripts\painel_atualizacao.pyw"
if not exist "%PAINEL%" set "PAINEL=scripts\painel_atualizacao.pyw"
set "VENV=%LOCALAPPDATA%\ImportacoesLATAM\venv"
set "VPY=%VENV%\Scripts\python.exe"
set "VPYW=%VENV%\Scripts\pythonw.exe"

if exist "%VPY%" (
    "%VPY%" -c "import pandas, openpyxl, win32com.client" >nul 2>&1 && goto abrir
)

echo Preparando o ambiente Python deste computador (so na primeira vez)...
echo.
call :achar_python
if not defined BASEPY (
    echo Nenhum Python foi encontrado neste computador.
    echo Instale o Anaconda ou o Python 3 e rode este arquivo de novo.
    goto falhou
)
echo Python encontrado: %BASEPY%
if not exist "%VPY%" (
    echo Criando o ambiente em %VENV% ...
    "%BASEPY%" -m venv "%VENV%" || goto falhou
)
echo Instalando os pacotes (pandas, openpyxl, pywin32). Pode levar alguns minutos...
"%VPY%" -m pip install --upgrade pip >nul 2>&1
"%VPY%" -m pip install pandas openpyxl pywin32 || goto falhou
"%VPY%" -c "import pandas, openpyxl, win32com.client" || goto falhou
echo.
echo Ambiente pronto. Abrindo o painel...

:abrir
start "" "%VPYW%" "%PAINEL%"
exit /b 0

:falhou
echo.
echo Nao foi possivel preparar o ambiente. Veja a mensagem acima
echo ou envie um print para o responsavel pelo processo.
pause
exit /b 1

:achar_python
set "BASEPY="
for %%P in ("%LOCALAPPDATA%\anaconda3\python.exe" "%USERPROFILE%\anaconda3\python.exe" "%ProgramData%\anaconda3\python.exe" "%LOCALAPPDATA%\miniconda3\python.exe" "%USERPROFILE%\miniconda3\python.exe" "%ProgramData%\miniconda3\python.exe") do (
    if not defined BASEPY if exist %%P set "BASEPY=%%~P"
)
if defined BASEPY exit /b 0
for /f "delims=" %%P in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "BASEPY=%%P"
if defined BASEPY exit /b 0
for /f "delims=" %%P in ('python -c "import sys;print(sys.executable)" 2^>nul') do set "BASEPY=%%P"
exit /b 0
