import sys
import os

# Adiciona o diretório pai (sistema/) ao path para importar app.py
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from app import app
from database import init_db

# Inicializa tabelas na primeira execução
init_db()
