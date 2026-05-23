import re

import pandas as pd

INVALIDOS = {"f", "F", "?"}


def limpar_preco(valor) -> float:
    """Converte um valor de célula em float, retornando NaN se inválido."""
    if pd.isna(valor):
        return float("nan")
    s = str(valor).strip()
    if s in INVALIDOS or s == "":
        return float("nan")
    s = re.sub(r"\s+", "", s)
    try:
        return float(s)
    except ValueError:
        return float("nan")


def _montar_nome_produto(df_raw: pd.DataFrame, fornecedores: list[str]) -> list:
    """
    Reconstrói nomes completos de produtos tratando subitens e categorias
    (linhas que terminam em ':' sem preço são prefixo de grupo).
    """
    col_produto = df_raw.columns[1]
    nomes, prefixo = [], ""

    for _, row in df_raw.iterrows():
        nome = str(row[col_produto]).strip() if pd.notna(row[col_produto]) else ""
        if not nome or nome == "nan":
            nomes.append(None)
            continue

        fornecedor_cols = df_raw.columns[3 : 3 + len(fornecedores)]
        sem_preco = all(
            pd.isna(row[c]) or str(row[c]).strip() in INVALIDOS | {""}
            for c in fornecedor_cols
        )

        if nome.endswith(":") and sem_preco:
            prefixo = nome + " "
            nomes.append(None)
        else:
            venda = row[df_raw.columns[0]]
            eh_subitem = pd.isna(venda) and len(nome.split()) <= 2 and prefixo
            nomes.append(prefixo + nome if eh_subitem else nome)
            if not eh_subitem:
                prefixo = ""

    return nomes


def carregar_planilha(arquivo: str) -> tuple[pd.DataFrame, list[str]]:
    """
    Lê o Excel de RELAÇÃO DE COMPRA e detecta automaticamente os fornecedores.
    Retorna (DataFrame limpo, lista de fornecedores).
    """
    df_raw = pd.read_excel(arquivo, header=0)

    # Detecta se a última coluna é 'obs' ou um fornecedor real
    ultima_col = str(df_raw.columns[-1]).strip().lower()
    nomes_obs = {"obs", "observacao", "observacoes", "observação", "observações", "nan"}
    eh_obs = ultima_col in nomes_obs or ultima_col.startswith("unnamed")

    if not eh_obs:
        valores_ultima = pd.to_numeric(df_raw.iloc[:, -1], errors="coerce")
        eh_obs = valores_ultima.notna().sum() == 0

    if eh_obs:
        fornecedores = list(df_raw.columns[3:-1])
        df_raw.columns = ["venda", "produto_orig", "quant"] + fornecedores + ["obs"]
    else:
        fornecedores = list(df_raw.columns[3:])
        df_raw.columns = ["venda", "produto_orig", "quant"] + fornecedores

    df_raw = df_raw.dropna(how="all")
    df_raw["produto"] = _montar_nome_produto(df_raw, fornecedores)
    df_raw = df_raw[df_raw["produto"].notna()].reset_index(drop=True)

    for f in fornecedores:
        df_raw[f] = df_raw[f].apply(limpar_preco)

    df_raw["quant"] = df_raw["quant"].astype(str).str.strip().replace("nan", "—")
    df_raw["venda"] = pd.to_numeric(df_raw["venda"], errors="coerce")

    return df_raw[["produto", "quant", "venda"] + fornecedores], fornecedores


def calcular_menor(df: pd.DataFrame, fornecedores: list[str]) -> pd.DataFrame:
    """
    Adiciona colunas: menor_preco, melhor_forn e lucro_pct ao DataFrame.
    lucro_pct = (venda - menor_preco) / menor_preco * 100
    """
    precos = df[fornecedores]
    sem_preco = precos.isna().all(axis=1)

    df["menor_preco"] = precos.min(axis=1)

    melhor = []
    for i, row in precos.iterrows():
        melhor.append("—" if sem_preco[i] else row.idxmin(skipna=True))
    df["melhor_forn"] = melhor
    df.loc[sem_preco, "menor_preco"] = float("nan")

    def _lucro(row):
        v, m = row["venda"], row["menor_preco"]
        if pd.isna(v) or pd.isna(m) or m == 0:
            return float("nan")
        return (v - m) / m * 100

    df["lucro_pct"] = df.apply(_lucro, axis=1)
    return df
