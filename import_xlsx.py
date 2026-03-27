"""
Importa a planilha para o banco (SQLite local ou PostgreSQL via DATABASE_URL).
Execute uma vez: python import_xlsx.py

Para importar direto no Neon (produção):
  set DATABASE_URL=postgresql://...
  python import_xlsx.py
"""
import os
import sys
import openpyxl

# Carrega .env se existir
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

from database import get_db, init_db, SQL_UPSERT_PRECO, SQL_INSERT_FORNECEDOR

XLSX_PATH = os.path.join(os.path.dirname(__file__), '..', 'Lista Compras Flecha Verda.xlsx')


def limpar(val):
    return str(val).strip() if val is not None else None


def importar():
    init_db()
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws = wb.active

    conn = get_db()
    conn.execute("DELETE FROM precos")
    conn.execute("DELETE FROM movimentacoes_estoque")
    conn.execute("DELETE FROM pedido_itens")
    conn.execute("DELETE FROM pedidos")
    conn.execute("DELETE FROM produtos")
    conn.execute("DELETE FROM fornecedores")
    conn.commit()

    fornecedor_ids = {}

    def get_ou_cria_fornecedor(nome):
        nome = limpar(nome)
        if not nome:
            return None
        if nome not in fornecedor_ids:
            conn.execute(SQL_INSERT_FORNECEDOR, (nome,))
            conn.commit()
            row = conn.execute(
                "SELECT id FROM fornecedores WHERE nome = ?", (nome,)
            ).fetchone()
            fornecedor_ids[nome] = row['id']
        return fornecedor_ids[nome]

    importados = 0
    ignorados  = 0

    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        categoria    = limpar(row[0])
        subcategoria = limpar(row[1])
        nome         = limpar(row[2])
        tipo_modelo  = limpar(row[3])
        descricao    = limpar(row[4])
        quantidade   = row[5] if isinstance(row[5], (int, float)) else 0
        forn_nomes   = [row[6], row[7], row[8], row[9], row[10]]
        forn_precos  = [row[11], row[12], row[13], row[14], row[15]]
        markup       = row[21] if isinstance(row[21], (int, float)) else 1.0

        if not categoria or not nome:
            ignorados += 1
            continue

        categoria = categoria.strip()

        produto_id = conn.insert(
            "INSERT INTO produtos (categoria,subcategoria,nome,tipo_modelo,descricao,quantidade,markup) "
            "VALUES (?,?,?,?,?,?,?)",
            (categoria, subcategoria, nome, tipo_modelo, descricao, int(quantidade), markup)
        )

        for forn_nome, preco in zip(forn_nomes, forn_precos):
            if not forn_nome:
                continue
            if not isinstance(preco, (int, float)) or preco <= 0:
                continue
            forn_id = get_ou_cria_fornecedor(forn_nome)
            if forn_id:
                try:
                    conn.execute(SQL_UPSERT_PRECO, (produto_id, forn_id, float(preco)))
                except Exception as e:
                    print(f"  Aviso linha {row_idx}: {e}")

        conn.commit()
        importados += 1

    conn.close()
    print(f"Concluído: {importados} produtos | {ignorados} ignorados | {len(fornecedor_ids)} fornecedores")


if __name__ == '__main__':
    importar()
