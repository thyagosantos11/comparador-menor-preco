"""Price parsing, workbook normalization, and comparison calculations."""

import re

import pandas as pd

from constants import COR_HEADER, COR_LINHA_PAR, COR_MENOR, INVALIDOS


def limpar_preco(valor):
    if pd.isna(valor): return float("nan")
    s = str(valor).strip()
    if s in INVALIDOS or s == "": return float("nan")
    s = re.sub(r"[^\d,\.\-]", "", s)
    if "," in s and "." in s: s = s.replace(".", "").replace(",", ".")
    elif "," in s: s = s.replace(",", ".")
    try: return float(s)
    except ValueError: return float("nan")

def montar_nome_produto(df_raw, fornecedores):
    col_produto = df_raw.columns[1]
    nomes, prefixo = [], ""
    for _, row in df_raw.iterrows():
        nome = str(row[col_produto]).strip() if pd.notna(row[col_produto]) else ""
        if not nome or nome == "nan":
            nomes.append(None); continue
        fornecedor_cols = df_raw.columns[3:3+len(fornecedores)]
        sem_preco = all(pd.isna(row[c]) or str(row[c]).strip() in INVALIDOS | {""} for c in fornecedor_cols)
        if nome.endswith(":") and sem_preco:
            prefixo = nome + " "; nomes.append(None)
        else:
            venda = row[df_raw.columns[0]]
            eh_subitem = pd.isna(venda) and len(nome.split()) <= 2 and prefixo
            nomes.append(prefixo + nome if eh_subitem else nome)
            if not eh_subitem: prefixo = ""
    return nomes

def carregar_planilha(arquivo):
    df_raw = pd.read_excel(arquivo, header=0)
    fornecedores = list(df_raw.columns[3:-1])
    df_raw.columns = ["venda", "produto_orig", "quant"] + fornecedores + ["obs"]
    df_raw = df_raw.dropna(how="all")
    df_raw["produto"] = montar_nome_produto(df_raw, fornecedores)
    df_raw = df_raw[df_raw["produto"].notna()].reset_index(drop=True)
    for f in fornecedores:
        df_raw[f] = df_raw[f].apply(limpar_preco)
    df_raw["quant"] = df_raw["quant"].astype(str).str.strip().replace("nan", "—")
    df_raw["venda"] = pd.to_numeric(df_raw["venda"], errors="coerce")
    return df_raw[["produto", "quant", "venda"] + fornecedores], fornecedores

def calcular_menor(df, fornecedores):
    precos = df[fornecedores]
    sem_preco = precos.isna().all(axis=1)
    df["menor_preco"] = precos.min(axis=1)
    melhor = []
    for i, row in precos.iterrows():
        melhor.append("—" if sem_preco[i] else row.idxmin(skipna=True))
    df["melhor_forn"] = melhor
    df.loc[sem_preco, "menor_preco"] = float("nan")
    # Calcula % de lucro: (venda - menor_preco) / menor_preco * 100
    def calc_lucro(row):
        v = row["venda"]
        m = row["menor_preco"]
        if pd.isna(v) or pd.isna(m) or m == 0:
            return float("nan")
        return (v - m) / m * 100
    df["lucro_pct"] = df.apply(calc_lucro, axis=1)
    return df
