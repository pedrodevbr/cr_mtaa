@echo off
title Sistema CR - Itaipu Binacional
cd /d "%~dp0"

echo.
echo  =====================================================
echo   Sistema CR - Itaipu Binacional
echo  =====================================================
echo.

:: Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERRO] Python nao encontrado. Instale em https://python.org
    pause
    exit /b
)

:: Create virtual environment if not exists
if not exist ".venv" (
    echo  [1/3] Criando ambiente virtual...
    python -m venv .venv
)

:: Activate and install dependencies
echo  [2/3] Instalando dependencias...
call .venv\Scripts\activate.bat
pip install -r requirements.txt -q --disable-pip-version-check

:: Launch app
echo  [3/3] Iniciando aplicacao...
echo.
echo  Acesse: http://localhost:8501
echo  Pressione Ctrl+C para encerrar.
echo.
streamlit run app.py --server.port 8501 --server.headless false --browser.gatherUsageStats false

pause
