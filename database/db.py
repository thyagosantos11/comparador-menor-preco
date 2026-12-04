"""SQLite persistence, schema migrations, and database backups."""

import json
import sqlite3
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd

from core.comparador import limpar_preco

DB_PATH = Path.home() / ".comparador_precos.db"
BACKUP_DIR = DB_PATH.parent / "comparador_precos_backups"
DATA_FILE = Path.home() / ".comparador_pedidos.json"


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout=5000")
    return conn

def backup_sqlite(source_path, destination_path):
    """Create a consistent SQLite snapshot, including committed WAL data."""
    source_path = Path(source_path)
    destination_path = Path(destination_path)
    destination_path.parent.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(source_path) as source:
        with sqlite3.connect(destination_path) as destination:
            source.backup(destination)
            result = destination.execute("PRAGMA integrity_check").fetchone()[0]
            if result != "ok":
                raise sqlite3.DatabaseError(f"A cópia não passou na verificação de integridade: {result}")

def criar_backup_automatico():
    """Save an automatic database snapshot and keep the 14 newest."""
    if not DB_PATH.exists() or DB_PATH.stat().st_size == 0:
        return None
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    destination = BACKUP_DIR / f"comparador_precos_auto_{stamp}.db"
    backup_sqlite(DB_PATH, destination)
    backups = sorted(BACKUP_DIR.glob("comparador_precos_auto_*.db"), key=lambda path: path.stat().st_mtime, reverse=True)
    for old_backup in backups[14:]:
        try:
            old_backup.unlink()
        except OSError:
            pass
    return destination

def init_db():
    # Keep the pre-migration database intact before any schema changes.
    if DB_PATH.exists() and DB_PATH.stat().st_size:
        with sqlite3.connect(DB_PATH) as existing:
            tables = {row[0] for row in existing.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            needs_migration = False
            if "produtos" in tables:
                product_columns = {row[1] for row in existing.execute("PRAGMA table_info(produtos)")}
                needs_migration = "unidade" in product_columns or not {"categoria", "quant"}.issubset(product_columns)
            if "fornecedores" in tables:
                supplier_columns = {row[1] for row in existing.execute("PRAGMA table_info(fornecedores)")}
                needs_migration = needs_migration or not {"telefone", "foto"}.issubset(supplier_columns)
            required_tables = {"produtos", "fornecedores", "cotacoes", "configuracoes", "pedido_rascunho", "modelos_pedido"}
            needs_migration = needs_migration or not required_tables.issubset(tables)
        if needs_migration:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            migration_backup = BACKUP_DIR / f"comparador_precos_pre_migracao_{timestamp}.db"
            backup_sqlite(DB_PATH, migration_backup)
    with get_conn() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS produtos (
                id      INTEGER PRIMARY KEY AUTOINCREMENT,
                nome    TEXT NOT NULL UNIQUE,
                venda   REAL,
                categoria TEXT NOT NULL DEFAULT '',
                quant TEXT NOT NULL DEFAULT '1'
            );
            CREATE TABLE IF NOT EXISTS fornecedores (
                id   INTEGER PRIMARY KEY AUTOINCREMENT,
                nome TEXT NOT NULL UNIQUE,
                telefone TEXT NOT NULL DEFAULT '',
                foto BLOB
            );
            CREATE TABLE IF NOT EXISTS cotacoes (
                id INTEGER PRIMARY KEY AUTOINCREMENT, produto_id INTEGER NOT NULL,
                fornecedor_id INTEGER NOT NULL, preco REAL NOT NULL, data TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS configuracoes (chave TEXT PRIMARY KEY, valor TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS pedido_rascunho (produto_id INTEGER PRIMARY KEY, quantidade TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS modelos_pedido (id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT NOT NULL UNIQUE, itens_json TEXT NOT NULL, atualizado TEXT NOT NULL);
        """)
        cols = {r["name"] for r in conn.execute("PRAGMA table_info(produtos)")}
        if "unidade" in cols:
            conn.execute("CREATE TABLE produtos_novo (id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT NOT NULL UNIQUE, venda REAL, categoria TEXT NOT NULL DEFAULT '', quant TEXT NOT NULL DEFAULT '1')")
            conn.execute("INSERT INTO produtos_novo(id,nome,venda,categoria,quant) SELECT id,nome,venda,'',unidade FROM produtos")
            conn.execute("DROP TABLE produtos")
            conn.execute("ALTER TABLE produtos_novo RENAME TO produtos")
        conn.execute("INSERT OR IGNORE INTO configuracoes VALUES ('margem_minima','20')")
        pcols = {r["name"] for r in conn.execute("PRAGMA table_info(produtos)")}
        if "categoria" not in pcols: conn.execute("ALTER TABLE produtos ADD COLUMN categoria TEXT NOT NULL DEFAULT ''")
        if "quant" not in pcols: conn.execute("ALTER TABLE produtos ADD COLUMN quant TEXT NOT NULL DEFAULT '1'")
        fcols = {r["name"] for r in conn.execute("PRAGMA table_info(fornecedores)")}
        if "telefone" not in fcols: conn.execute("ALTER TABLE fornecedores ADD COLUMN telefone TEXT NOT NULL DEFAULT ''")
        if "foto" not in fcols: conn.execute("ALTER TABLE fornecedores ADD COLUMN foto BLOB")

def normalizar_texto_busca(valor):
    texto = unicodedata.normalize("NFD", str(valor or ""))
    sem_acentos = "".join(char for char in texto if unicodedata.category(char) != "Mn")
    return sem_acentos.casefold().strip()

def db_produtos(busca="", categoria="Todas as categorias"):
    with get_conn() as conn:
        if categoria and categoria != "Todas as categorias":
            rows = conn.execute("SELECT * FROM produtos WHERE categoria=? ORDER BY nome", (categoria,)).fetchall()
        else:
            rows = conn.execute("SELECT * FROM produtos ORDER BY nome").fetchall()
    produtos = [dict(row) for row in rows]
    termo = normalizar_texto_busca(busca)
    if termo:
        produtos = [produto for produto in produtos if termo in normalizar_texto_busca(produto.get("nome", ""))]
    return produtos

def db_produto_por_nome(nome):
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM produtos WHERE UPPER(nome)=UPPER(?)", (str(nome).strip(),)).fetchone()
    return dict(row) if row else None

def db_categorias():
    with get_conn() as conn:
        return [r[0] for r in conn.execute("SELECT DISTINCT categoria FROM produtos WHERE TRIM(categoria)<>'' ORDER BY categoria COLLATE NOCASE")]

def db_add_produto(nome, unidade='', venda=None):
    with get_conn() as conn:
        conn.execute("INSERT INTO produtos (nome,venda) VALUES (?,?) ON CONFLICT(nome) DO UPDATE SET venda=excluded.venda", (nome.strip().upper(), venda))

def db_save_produto(nome, venda=None, categoria='', pid=None, quant='1'):
    with get_conn() as conn:
        if pid:
            conn.execute("UPDATE produtos SET nome=?,venda=?,categoria=?,quant=? WHERE id=?", (nome.strip().upper(), venda, categoria.strip(), quant.strip() or '1', pid))
        else:
            conn.execute("INSERT INTO produtos(nome,venda,categoria,quant) VALUES(?,?,?,?) ON CONFLICT(nome) DO UPDATE SET venda=excluded.venda,categoria=excluded.categoria,quant=excluded.quant", (nome.strip().upper(), venda, categoria.strip(), quant.strip() or '1'))

def db_load_draft():
    with get_conn() as conn:
        return {r['produto_id']:r['quantidade'] for r in conn.execute('SELECT * FROM pedido_rascunho')}

def db_save_draft(draft):
    with get_conn() as conn:
        conn.execute('DELETE FROM pedido_rascunho')
        conn.executemany('INSERT INTO pedido_rascunho VALUES (?,?)', [(int(k),str(v)) for k,v in draft.items()])

def db_save_model(nome, itens):
    with get_conn() as conn:
        conn.execute("INSERT INTO modelos_pedido(nome,itens_json,atualizado) VALUES(?,?,?) ON CONFLICT(nome) DO UPDATE SET itens_json=excluded.itens_json,atualizado=excluded.atualizado", (nome.strip(),json.dumps(itens,ensure_ascii=False),datetime.now().strftime('%Y-%m-%d %H:%M:%S')))

def db_model_names():
    with get_conn() as conn: return [r[0] for r in conn.execute("SELECT nome FROM modelos_pedido ORDER BY nome COLLATE NOCASE")]

def db_load_model(nome):
    with get_conn() as conn: row=conn.execute("SELECT itens_json FROM modelos_pedido WHERE nome=?",(nome,)).fetchone()
    return json.loads(row['itens_json']) if row else {}

def db_historico_precos(produto, fornecedor=None):
    sql="""SELECT c.data,c.preco,f.nome fornecedor FROM cotacoes c
        JOIN produtos p ON p.id=c.produto_id JOIN fornecedores f ON f.id=c.fornecedor_id
        WHERE p.nome=?"""
    args=[produto]
    if fornecedor and fornecedor != "Todos os fornecedores": sql += " AND f.nome=?"; args.append(fornecedor)
    sql += " ORDER BY c.data,c.id"
    with get_conn() as conn: return [dict(r) for r in conn.execute(sql,args).fetchall()]

def db_set_margem(valor):
    with get_conn() as conn:
        conn.execute("INSERT INTO configuracoes VALUES('margem_minima',?) ON CONFLICT(chave) DO UPDATE SET valor=excluded.valor", (str(valor),))

def db_margem():
    with get_conn() as conn:
        return float(conn.execute("SELECT valor FROM configuracoes WHERE chave='margem_minima'").fetchone()[0])

def db_set_fornecedores_comparacao(nomes):
    unicos = list(dict.fromkeys(str(nome).strip() for nome in nomes if str(nome).strip()))
    with get_conn() as conn:
        conn.execute("INSERT INTO configuracoes(chave,valor) VALUES('fornecedores_comparacao',?) ON CONFLICT(chave) DO UPDATE SET valor=excluded.valor", (json.dumps(unicos, ensure_ascii=False),))

def db_get_fornecedores_comparacao():
    with get_conn() as conn:
        row = conn.execute("SELECT valor FROM configuracoes WHERE chave='fornecedores_comparacao'").fetchone()
    if not row: return []
    try: return json.loads(row['valor'])
    except (TypeError, ValueError): return []

def db_save_quote(produto, fornecedor, preco):
    with get_conn() as conn:
        conn.execute('INSERT OR IGNORE INTO produtos(nome) VALUES (?)',(produto.strip().upper(),))
        p=conn.execute('SELECT id FROM produtos WHERE nome=?',(produto.strip().upper(),)).fetchone()
        conn.execute('INSERT OR IGNORE INTO fornecedores(nome) VALUES (?)',(fornecedor.strip(),))
        f=conn.execute('SELECT id FROM fornecedores WHERE nome=?',(fornecedor.strip(),)).fetchone()
        anterior=conn.execute('SELECT preco FROM cotacoes WHERE produto_id=? AND fornecedor_id=? ORDER BY data DESC,id DESC LIMIT 1',(p['id'],f['id'])).fetchone()
        conn.execute('INSERT INTO cotacoes(produto_id,fornecedor_id,preco,data) VALUES (?,?,?,?)',(p['id'],f['id'],float(preco),datetime.now().strftime('%Y-%m-%d')))
        return float(anterior['preco']) if anterior else None

def import_quote(path, fornecedor):
    df=pd.read_excel(path); df.columns=[str(c).strip().upper() for c in df.columns]
    if 'PRODUTO' not in df: raise ValueError('Coluna Produto não encontrada.')
    col=next((c for c in df.columns if 'PREÇO' in c or 'PRECO' in c),None)
    if not col: raise ValueError('Coluna Preço Unitário não encontrada.')
    n=0
    for _,row in df.iterrows():
        nome=str(row['PRODUTO']).strip(); preco=limpar_preco(row[col])
        if nome and nome.lower()!='nan' and pd.notna(preco): db_save_quote(nome,fornecedor,preco); n+=1
    return n

def db_remove_produto(pid):
    with get_conn() as conn:
        conn.execute("DELETE FROM produtos WHERE id=?", (pid,))

def db_fornecedores():
    with get_conn() as conn:
        rows = conn.execute("SELECT * FROM fornecedores ORDER BY nome").fetchall()
    return [dict(r) for r in rows]

def db_ranking_fornecedores():
    """Rank suppliers by product wins, using average quoted price as a tiebreaker."""
    with get_conn() as conn:
        suppliers = {r["id"]: {"id": r["id"], "nome": r["nome"], "telefone": r["telefone"], "foto": r["foto"], "vitorias": 0, "total": 0.0, "cotacoes": 0} for r in conn.execute("SELECT * FROM fornecedores")}
        quotes = conn.execute("""SELECT c.produto_id,c.fornecedor_id,c.preco FROM cotacoes c
            WHERE c.id=(SELECT c2.id FROM cotacoes c2 WHERE c2.produto_id=c.produto_id AND c2.fornecedor_id=c.fornecedor_id ORDER BY c2.data DESC,c2.id DESC LIMIT 1)""").fetchall()
    by_product = {}
    for quote in quotes:
        supplier = suppliers.get(quote["fornecedor_id"])
        if supplier is None: continue
        supplier["total"] += float(quote["preco"]); supplier["cotacoes"] += 1
        by_product.setdefault(quote["produto_id"], []).append((quote["fornecedor_id"], float(quote["preco"])))
    for offers in by_product.values():
        lowest = min(price for _, price in offers)
        for supplier_id, price in offers:
            if abs(price-lowest) < 0.000001: suppliers[supplier_id]["vitorias"] += 1
    for supplier in suppliers.values():
        supplier["preco_medio"] = supplier["total"] / supplier["cotacoes"] if supplier["cotacoes"] else None
    return sorted(suppliers.values(), key=lambda x: (-x["vitorias"], x["preco_medio"] if x["preco_medio"] is not None else float("inf"), x["nome"].casefold()))

def db_fornecedores_unicos():
    nomes = []
    vistos = set()
    for fornecedor in db_fornecedores():
        nome = fornecedor["nome"].strip()
        chave = nome.casefold()
        if chave and chave not in vistos:
            vistos.add(chave)
            nomes.append(nome)
    return nomes

def db_precos_recentes_produto(nome_produto):
    with get_conn() as conn:
        rows = conn.execute("""SELECT f.nome,c.preco,c.data,c.id FROM cotacoes c
            JOIN fornecedores f ON f.id=c.fornecedor_id JOIN produtos p ON p.id=c.produto_id
            WHERE p.nome=? ORDER BY c.data,c.id""", (nome_produto,)).fetchall()
    canonical = {name.casefold(): name for name in db_fornecedores_unicos()}
    latest = {}
    for row in rows:
        key = row["nome"].strip().casefold()
        label = canonical.get(key, row["nome"].strip())
        if label not in latest or (row["data"], row["id"]) > latest[label][0]:
            latest[label] = ((row["data"], row["id"]), float(row["preco"]))
    return {name: values[1] for name, values in latest.items()}

def db_precos_recentes_catalogo():
    canonical = {name.casefold(): name for name in db_fornecedores_unicos()}
    with get_conn() as conn:
        rows = conn.execute("""SELECT p.nome produto,f.nome fornecedor,c.preco,c.data,c.id FROM cotacoes c
            JOIN produtos p ON p.id=c.produto_id JOIN fornecedores f ON f.id=c.fornecedor_id
            WHERE c.id=(SELECT c2.id FROM cotacoes c2 WHERE c2.produto_id=c.produto_id AND c2.fornecedor_id=c.fornecedor_id ORDER BY c2.data DESC,c2.id DESC LIMIT 1)
            ORDER BY c.data,c.id""").fetchall()
    latest = {}
    for row in rows:
        supplier = canonical.get(row["fornecedor"].strip().casefold(), row["fornecedor"].strip())
        key = (row["produto"], supplier)
        stamp = (row["data"], row["id"])
        if key not in latest or stamp > latest[key][0]:
            latest[key] = (stamp, float(row["preco"]))
    result = {}
    for (product, supplier), (_, price) in latest.items():
        result.setdefault(product, {})[supplier] = price
    return result

def db_add_fornecedor(nome, telefone=''):
    with get_conn() as conn:
        if conn.execute("SELECT 1 FROM fornecedores WHERE UPPER(nome)=UPPER(?)", (nome.strip(),)).fetchone():
            raise sqlite3.IntegrityError("Fornecedor já cadastrado")
        conn.execute("INSERT INTO fornecedores (nome,telefone) VALUES (?,?)", (nome.strip(),telefone.strip()))

def db_update_fornecedor(fid, nome, telefone, foto=None):
    with get_conn() as conn:
        old=conn.execute("SELECT nome FROM fornecedores WHERE id=?",(fid,)).fetchone()
        if foto is None:
            conn.execute("UPDATE fornecedores SET nome=?,telefone=? WHERE id=?", (nome.strip(),telefone.strip(),fid))
        else:
            conn.execute("UPDATE fornecedores SET nome=?,telefone=?,foto=? WHERE id=?", (nome.strip(),telefone.strip(),foto,fid))
        if old:
            row=conn.execute("SELECT valor FROM configuracoes WHERE chave='fornecedores_comparacao'").fetchone()
            if row:
                try:
                    names=json.loads(row['valor'])
                    names=[nome.strip() if x==old['nome'] else x for x in names]
                    conn.execute("UPDATE configuracoes SET valor=? WHERE chave='fornecedores_comparacao'",(json.dumps(list(dict.fromkeys(names)),ensure_ascii=False),))
                except (TypeError,ValueError): pass

def db_remove_fornecedor(fid):
    with get_conn() as conn:
        old=conn.execute("SELECT nome FROM fornecedores WHERE id=?",(fid,)).fetchone()
        conn.execute("DELETE FROM fornecedores WHERE id=?", (fid,))
        if old:
            row=conn.execute("SELECT valor FROM configuracoes WHERE chave='fornecedores_comparacao'").fetchone()
            if row:
                try:
                    names=[x for x in json.loads(row['valor']) if x!=old['nome']]
                    conn.execute("UPDATE configuracoes SET valor=? WHERE chave='fornecedores_comparacao'",(json.dumps(names,ensure_ascii=False),))
                except (TypeError,ValueError): pass

def db_importar_excel(caminho):
    df = pd.read_excel(caminho, header=0)
    cols = [str(c).strip().upper() for c in df.columns]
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
                parsed = limpar_preco(row[venda_col])
                venda = None if pd.isna(parsed) else float(parsed)
            raw_categoria = row.get("CATEGORIA", "")
            categoria = "" if pd.isna(raw_categoria) else str(raw_categoria).strip()
            raw_quant = row.get("QUANT", "1")
            quant = "1" if pd.isna(raw_quant) or not str(raw_quant).strip() else str(raw_quant).strip()
            conn.execute("INSERT INTO produtos(nome,venda,categoria,quant) VALUES(?,?,?,?) ON CONFLICT(nome) DO UPDATE SET venda=COALESCE(excluded.venda,produtos.venda),categoria=CASE WHEN excluded.categoria='' THEN produtos.categoria ELSE excluded.categoria END,quant=CASE WHEN excluded.quant='' THEN produtos.quant ELSE excluded.quant END", (nome.upper(),venda,categoria,quant))
            importados += 1
    return importados

def carregar_dados_pedido():
    if DATA_FILE.exists():
        try:
            with open(DATA_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"produtos": [], "fornecedores": []}

def salvar_dados_pedido(dados):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)
