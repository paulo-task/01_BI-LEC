@echo off
setlocal
title 01 Coletor Simples
cd /d "%~dp0"

where py >nul 2>nul
if errorlevel 1 goto python_missing

echo ======================================================
echo  PREPARANDO AMBIENTE DO COLETOR SIMPLES
echo ======================================================
py -m pip install --upgrade pip
if errorlevel 1 goto failed

py -m pip install -r requirements.txt
if errorlevel 1 goto failed

py -m playwright install chromium
if errorlevel 1 goto failed

echo.
echo [1/3] Executando Nao Visitadas...
py -u 04_Nao_Visitadas.py
if errorlevel 1 echo [AVISO] Nao Visitadas falhou; o workflow continua nesta etapa.

echo.
echo Aguardando 180 segundos...
timeout /t 180 /nobreak >nul

echo.
echo [2/3] Executando ELF Hora...
py -u 01_ELF_Hora.py
if errorlevel 1 goto failed

echo.
echo Aguardando 300 segundos...
timeout /t 300 /nobreak >nul

echo.
echo [3/3] Executando Coletor Simples...
py -u 00a_Coletor.py simples
if errorlevel 1 goto failed

echo.
echo ======================================================
echo [OK] Rotina concluida.
echo ======================================================
pause
exit /b 0

:python_missing
echo [ERRO] Python Launcher "py" nao encontrado. Instale o Python e tente novamente.
pause
exit /b 1

:failed
echo.
echo [ERRO] A rotina foi interrompida. Verifique a mensagem acima.
pause
exit /b 1
