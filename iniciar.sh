#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"

echo ""
echo " ====================================================="
echo "  Sistema CR - Itaipu Binacional"
echo " ====================================================="
echo ""

# Check Python
if ! command -v python3 &>/dev/null; then
    echo " [ERRO] Python 3 não encontrado."
    exit 1
fi

# Virtual environment
if [ ! -d ".venv" ]; then
    echo " [1/3] Criando ambiente virtual..."
    python3 -m venv .venv
fi

echo " [2/3] Instalando dependências..."
source .venv/bin/activate
pip install -r requirements.txt -q

echo " [3/3] Iniciando aplicação..."
echo ""
echo " Acesse: http://localhost:8501"
echo " Pressione Ctrl+C para encerrar."
echo ""
streamlit run app.py --server.port 8501 --server.headless false --browser.gatherUsageStats false
