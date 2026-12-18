@echo off
rem Mostra o Office instalado e o que sobrou. NAO remove nada.
rem Instrucoes: LEIA-ME.md (nesta pasta) ou opcao O do TecnoTools
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Pedindo permissao de administrador...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0remover-office.ps1" -SomenteVerificar
