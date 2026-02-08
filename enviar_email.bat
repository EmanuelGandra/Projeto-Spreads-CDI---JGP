@echo off
REM ================================
REM Batch para rodar DisparaRelatorio.py
REM ================================

REM Garante que o batch rode no proprio diretorio
cd /d "%~dp0"

echo.
echo ===== Rodando DisparaRelatorio.py =====
python DisparaRelatorio.py
if errorlevel 1 (
    echo ERRO ao executar DisparaRelatorio.py
    pause
    exit /b 1
)

echo.
echo ===== Execucao finalizada =====
pause
