import sqlite3
from pathlib import Path

import pandas as pd

DB_PATH = Path.home() / ".comparador_precos.db"


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    """Cria as tabelas se ainda não existirem."""
    with get_conn() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS produtos (
                id      INTEGER PRIMARY KEY AUTOINCREMENT,
                nome    TEXT NOT NULL UNIQUE,
                unidade TEXT NOT NULL DEFAULT 'un',
                venda   REAL
            );
            CREATE TABLE IF NOT EXISTS fornecedores (
                id   INTEGER PRIMARY KEY AUTOINCREMENT,
                nome TEXT NOT NULL UNIQUE
            );
        """)


# ── Produtos ──────────────────────────────────────────────────────────────────

def listar_produtos(busca: str = "") -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM produtos WHERE nome LIKE ? ORDER BY nome",
            (f"%{busca.upper()}%",),
        ).fetchall()
    return [dict(r) for r in rows]


def adicionar_produto(nome: str, unidade: str, venda: float | None = None) -> None:
    with get_conn() as conn:
        conn.execute(
            "INSERT OR IGNORE INTO produtos (nome, unidade, venda) VALUES (?,?,?)",
            (nome.strip().upper(), unidade.strip() or "un", venda),
        )


def remover_produto(produto_id: int) -> None:
    with get_conn() as conn:
        conn.execute("DELETE FROM produtos WHERE id=?", (produto_id,))


def importar_do_excel(caminho: str) -> int:
    """
    Lê colunas PRODUTO, QUANT e VENDA de um Excel e insere no banco.
    Retorna a quantidade de produtos importados.
    """
    df = pd.read_excel(caminho, header=0)
    cols = [c.strip().upper() for c in df.columns]
    df.columns = cols

    if "PRODUTO" not in cols:
        raise ValueError("Coluna PRODUTO não encontrada no arquivo.")

    venda_col = "VENDA" if "VENDA" in cols else None
    importados = 0

    with get_conn() as conn:
        for _, row in df.iterrows():
            nome = str(row["PRODUTO"]).strip()
            if not nome or nome.lower() == "nan":
                continue

            venda = None
            if venda_col:
                try:
                    venda = float(row[venda_col])
                except Exception:
                    venda = None

            unidade = "un"
            if "QUANT" in cols:
                q = str(row["QUANT"]).strip()
                if q and q.lower() != "nan":
                    unidade = q

            conn.execute(
                "INSERT OR IGNORE INTO produtos (nome, unidade, venda) VALUES (?,?,?)",
                (nome.upper(), unidade, venda),
            )
            importados += 1

    return importados


# ── Fornecedores ──────────────────────────────────────────────────────────────

def listar_fornecedores() -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute("SELECT * FROM fornecedores ORDER BY nome").fetchall()
    return [dict(r) for r in rows]


def adicionar_fornecedor(nome: str) -> None:
    with get_conn() as conn:
        conn.execute(
            "INSERT OR IGNORE INTO fornecedores (nome) VALUES (?)",
            (nome.strip(),),
        )


def remover_fornecedor(fornecedor_id: int) -> None:
    with get_conn() as conn:
        conn.execute("DELETE FROM fornecedores WHERE id=?", (fornecedor_id,))
