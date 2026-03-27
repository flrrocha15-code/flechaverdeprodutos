import os
import sqlite3

DATABASE_URL = os.environ.get('DATABASE_URL', '')
IS_PG = DATABASE_URL.startswith('postgres')

if IS_PG:
    import psycopg2
    import psycopg2.extras

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'flecha_verde.db')

# ── SQL helpers que diferem entre SQLite e PostgreSQL ─────────────────
SQL_UPSERT_PRECO = (
    "INSERT INTO precos (produto_id, fornecedor_id, preco_unitario) VALUES (%s,%s,%s) "
    "ON CONFLICT (produto_id, fornecedor_id) DO UPDATE SET preco_unitario = EXCLUDED.preco_unitario"
    if IS_PG else
    "INSERT OR REPLACE INTO precos (produto_id, fornecedor_id, preco_unitario) VALUES (?,?,?)"
)

SQL_INSERT_FORNECEDOR = (
    "INSERT INTO fornecedores (nome) VALUES (%s) ON CONFLICT (nome) DO NOTHING"
    if IS_PG else
    "INSERT OR IGNORE INTO fornecedores (nome) VALUES (?)"
)


# ── Cursor wrapper ─────────────────────────────────────────────────────

class _Cursor:
    """Cursor unificado: suporta .fetchone() e .fetchall() para ambos backends."""

    def __init__(self, cur, is_pg=False):
        self._cur = cur
        self._is_pg = is_pg

    def fetchone(self):
        row = self._cur.fetchone()
        return dict(row) if (row is not None and self._is_pg) else row

    def fetchall(self):
        rows = self._cur.fetchall() or []
        return [dict(r) for r in rows] if self._is_pg else rows


# ── Conexão unificada ──────────────────────────────────────────────────

class DB:
    """Conexão SQLite ou PostgreSQL com interface idêntica."""

    def __init__(self):
        if IS_PG:
            self._conn = psycopg2.connect(DATABASE_URL)
            self._conn.autocommit = False
        else:
            self._conn = sqlite3.connect(DB_PATH)
            self._conn.row_factory = sqlite3.Row
            self._conn.execute("PRAGMA foreign_keys = ON")

    @staticmethod
    def _sql(sql):
        """Converte SQL SQLite → PostgreSQL."""
        if IS_PG:
            sql = sql.replace('?', '%s')
            sql = sql.replace("DEFAULT (date('now'))", "DEFAULT CURRENT_DATE")
            sql = sql.replace("date('now')", "CURRENT_DATE")
        return sql

    def execute(self, sql, params=None):
        sql = self._sql(sql)
        if IS_PG:
            cur = self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
            cur.execute(sql, params or ())
            return _Cursor(cur, is_pg=True)
        else:
            cur = self._conn.execute(sql, params or ())
            return _Cursor(cur, is_pg=False)

    def insert(self, sql, params):
        """Executa INSERT e retorna o id gerado."""
        sql = self._sql(sql)
        if IS_PG:
            sql_r = sql.rstrip(';') + ' RETURNING id'
            cur = self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
            cur.execute(sql_r, params)
            return cur.fetchone()['id']
        else:
            cur = self._conn.execute(sql, params)
            return cur.lastrowid

    def commit(self):
        self._conn.commit()

    def close(self):
        self._conn.close()

    def rollback(self):
        self._conn.rollback()


def get_db():
    return DB()


# ── Schema ────────────────────────────────────────────────────────────

def _pg(sql):
    return (sql
        .replace('INTEGER PRIMARY KEY AUTOINCREMENT', 'SERIAL PRIMARY KEY')
        .replace("DEFAULT (date('now'))", "DEFAULT CURRENT_DATE"))


_TABLES = [
    """CREATE TABLE IF NOT EXISTS fornecedores (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nome TEXT NOT NULL UNIQUE
    )""",
    """CREATE TABLE IF NOT EXISTS produtos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        categoria TEXT NOT NULL,
        subcategoria TEXT,
        nome TEXT NOT NULL,
        tipo_modelo TEXT,
        descricao TEXT,
        quantidade INTEGER DEFAULT 0,
        markup REAL DEFAULT 1.0,
        ativo INTEGER DEFAULT 1,
        estoque_atual INTEGER DEFAULT 0,
        estoque_minimo INTEGER DEFAULT 0
    )""",
    """CREATE TABLE IF NOT EXISTS precos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        produto_id INTEGER NOT NULL,
        fornecedor_id INTEGER NOT NULL,
        preco_unitario REAL NOT NULL,
        FOREIGN KEY (produto_id) REFERENCES produtos(id) ON DELETE CASCADE,
        FOREIGN KEY (fornecedor_id) REFERENCES fornecedores(id) ON DELETE CASCADE,
        UNIQUE(produto_id, fornecedor_id)
    )""",
    """CREATE TABLE IF NOT EXISTS pedidos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        fornecedor_id INTEGER NOT NULL,
        data_criacao TEXT NOT NULL DEFAULT (date('now')),
        status TEXT NOT NULL DEFAULT 'rascunho',
        observacoes TEXT,
        estoque_baixado INTEGER DEFAULT 0,
        FOREIGN KEY (fornecedor_id) REFERENCES fornecedores(id)
    )""",
    """CREATE TABLE IF NOT EXISTS pedido_itens (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        pedido_id INTEGER NOT NULL,
        produto_id INTEGER NOT NULL,
        quantidade INTEGER NOT NULL DEFAULT 1,
        preco_unitario REAL NOT NULL,
        FOREIGN KEY (pedido_id) REFERENCES pedidos(id) ON DELETE CASCADE,
        FOREIGN KEY (produto_id) REFERENCES produtos(id)
    )""",
    """CREATE TABLE IF NOT EXISTS movimentacoes_estoque (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        produto_id INTEGER NOT NULL,
        tipo TEXT NOT NULL,
        quantidade INTEGER NOT NULL,
        pedido_id INTEGER,
        data TEXT NOT NULL DEFAULT (date('now')),
        observacoes TEXT,
        FOREIGN KEY (produto_id) REFERENCES produtos(id),
        FOREIGN KEY (pedido_id) REFERENCES pedidos(id)
    )""",
]

_EXTRA_COLS = [
    ("ALTER TABLE produtos ADD COLUMN estoque_atual INTEGER DEFAULT 0",
     "ALTER TABLE produtos ADD COLUMN IF NOT EXISTS estoque_atual INTEGER DEFAULT 0"),
    ("ALTER TABLE produtos ADD COLUMN estoque_minimo INTEGER DEFAULT 0",
     "ALTER TABLE produtos ADD COLUMN IF NOT EXISTS estoque_minimo INTEGER DEFAULT 0"),
    ("ALTER TABLE pedidos ADD COLUMN estoque_baixado INTEGER DEFAULT 0",
     "ALTER TABLE pedidos ADD COLUMN IF NOT EXISTS estoque_baixado INTEGER DEFAULT 0"),
]


def init_db():
    conn = get_db()
    for tbl in _TABLES:
        sql = _pg(tbl) if IS_PG else tbl
        try:
            conn.execute(sql)
            conn.commit()
        except Exception:
            if IS_PG:
                conn.rollback()

    for sqlite_sql, pg_sql in _EXTRA_COLS:
        sql = pg_sql if IS_PG else sqlite_sql
        try:
            conn.execute(sql)
            conn.commit()
        except Exception:
            if IS_PG:
                conn.rollback()

    conn.close()
