@echo off
echo ============================================
echo   Flecha Verde - Sistema de Produtos
echo ============================================
echo.

cd /d "%~dp0"

REM Verifica Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERRO] Python nao encontrado. Instale em python.org
    pause
    exit /b 1
)

REM Instala dependências se necessário
echo Verificando dependencias...
pip show flask >nul 2>&1 || pip install flask
pip show openpyxl >nul 2>&1 || pip install openpyxl

REM Importa planilha se banco ainda nao existe
if not exist flecha_verde.db (
    echo Importando planilha...
    python import_xlsx.py
    echo.
)

echo Iniciando servidor em http://localhost:5000
echo Pressione Ctrl+C para parar.
echo.
start "" http://localhost:5000
python app.py
pause
