@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title Envio de laudos ao Galileu
set "BASE=%LOCALAPPDATA%\galileu-automacao"
set "PY=%BASE%\python\python.exe"
set "APP=%~dp0sistema\enviar_laudos_galileu.py"
set "INSTALADOR=%~dp0sistema\instalar.ps1"

if exist "%BASE%\python\.pronto-v2" goto menu
powershell -NoProfile -ExecutionPolicy Bypass -File "%INSTALADOR%"
if errorlevel 1 goto falha_instalacao

:menu
cls
echo ==============================================================
echo                 ENVIO DE LAUDOS AO GALILEU
echo ==============================================================
echo.
echo   1 - Somente conferir (nao altera nada no Galileu)
echo   2 - Enviar e assinar, perguntando antes de cada laudo
echo   3 - Enviar e assinar todos os laudos conferidos
echo   4 - Configurar as pastas dos laudos assinados
echo   5 - Configurar a revisao do material (Llama local)
echo   6 - Reinstalar / atualizar o ambiente
echo.
echo   7 - Receber ocorrencias, iniciar e gerar o numero do laudo
echo   8 - Configurar a pasta das requisicoes baixadas
echo   9 - Refazer o protocolo de entrega (material e laudo) para a custodia
echo   0 - Sair
echo.
choice /c 1234567890 /n /m "Escolha uma opcao: "
set "OP=%errorlevel%"
echo.
if "%OP%"=="10" exit /b 0
if "%OP%"=="9" goto protocolo
if "%OP%"=="8" goto configurar_receber
if "%OP%"=="7" goto receber
if "%OP%"=="6" goto reinstalar
if "%OP%"=="5" goto configurar_ia
if "%OP%"=="4" goto configurar
if "%OP%"=="3" goto enviar_todos
if "%OP%"=="2" goto enviar_confirmando
"%PY%" "%APP%"
goto pausa

:enviar_confirmando
"%PY%" "%APP%" --enviar --confirmar
goto pausa

:enviar_todos
"%PY%" "%APP%" --enviar
goto pausa

:configurar
"%PY%" "%APP%" --configurar
goto menu

:configurar_ia
"%PY%" "%APP%" --configurar-ia
goto pausa

:receber
"%PY%" "%~dp0sistema\receber_ocorrencias.py"
goto pausa

:configurar_receber
"%PY%" "%~dp0sistema\receber_ocorrencias.py" --configurar
goto pausa

:protocolo
"%PY%" "%~dp0sistema\protocolo_entrega.py"
goto pausa

:reinstalar
powershell -NoProfile -ExecutionPolicy Bypass -File "%INSTALADOR%" -Forcar
goto pausa

:pausa
echo.
pause
goto menu

:falha_instalacao
echo.
pause
exit /b 1
