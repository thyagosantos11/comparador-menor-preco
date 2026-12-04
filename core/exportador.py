"""Excel report and purchase-order generation."""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from constants import COR_HEADER, COR_LINHA_PAR, COR_MENOR
from database.db import db_margem


def borda(cor="CCCCCC"):
    s = Side(style="thin", color=cor)
    return Border(left=s, right=s, top=s, bottom=s)

def cab(cell, texto, cor_bg=COR_HEADER):
    cell.value = texto
    cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    cell.fill = PatternFill("solid", start_color=cor_bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = borda("FFFFFF")

def cel(cell, valor, cor_fundo, bold=False, cor_fonte="000000", h_align="left", numero=False):
    cell.value = valor
    cell.font = Font(bold=bold, name="Arial", size=10, color=cor_fonte)
    cell.fill = PatternFill("solid", start_color=cor_fundo)
    cell.alignment = Alignment(horizontal=h_align, vertical="center")
    cell.border = borda()
    if numero and isinstance(valor, float) and not pd.isna(valor):
        cell.number_format = 'R$ #,##0.00'

def gerar_excel_comparacao(df, fornecedores, arquivo_saida):
    df.to_excel(arquivo_saida, index=False)
    wb = load_workbook(arquivo_saida)
    ws = wb.active
    ws.title = "Menor Preço por Produto"
    ws.delete_rows(1, ws.max_row)
    colunas = ["Produto", "Quant.", "Venda (R$)"] + [f.capitalize() for f in fornecedores] + ["Menor Preço", "Melhor Fornecedor", "% Lucro"]
    for ci, titulo in enumerate(colunas, 1):
        cab(ws.cell(row=1, column=ci), titulo)
    ws.row_dimensions[1].height = 30
    for ri, (_, row) in enumerate(df.iterrows(), start=2):
        fundo = COR_LINHA_PAR if ri % 2 == 0 else "FFFFFF"
        menor = row["menor_preco"]
        melhor = row["melhor_forn"]
        venda = row["venda"]
        lucro = row["lucro_pct"]

        cel(ws.cell(ri, 1), row["produto"], fundo, bold=True)
        cel(ws.cell(ri, 2), row["quant"], fundo, h_align="center")

        # Coluna Venda
        val_venda = venda if pd.notna(venda) else "—"
        cel(ws.cell(ri, 3), val_venda, fundo, h_align="center", numero=True)

        for ci, forn in enumerate(fornecedores, start=4):
            preco = row[forn]
            eh_menor = pd.notna(preco) and pd.notna(menor) and abs(preco - menor) < 0.001
            fg = COR_MENOR if eh_menor else fundo
            cor_txt = "276221" if eh_menor else "000000"
            val = preco if pd.notna(preco) else "—"
            cel(ws.cell(ri, ci), val, fg, bold=eh_menor, cor_fonte=cor_txt, h_align="center", numero=True)

        ci_menor = len(fornecedores) + 4
        val_menor = menor if pd.notna(menor) else "—"
        cel(ws.cell(ri, ci_menor), val_menor, COR_MENOR, bold=True, cor_fonte="276221", h_align="center", numero=True)
        cel(ws.cell(ri, ci_menor + 1), melhor.capitalize() if melhor != "—" else "—", fundo, h_align="center")

        # Coluna % Lucro com cor condicional
        ci_lucro = ci_menor + 2
        if pd.notna(lucro):
            if lucro < db_margem():
                cor_lucro_bg = "FDECEA"
                cor_lucro_txt = "A32D2D"
            else:
                cor_lucro_bg = "C6EFCE"
                cor_lucro_txt = "276221"
            c = ws.cell(ri, ci_lucro)
            c.value = lucro / 100
            c.font = Font(bold=True, name="Arial", size=10, color=cor_lucro_txt)
            c.fill = PatternFill("solid", start_color=cor_lucro_bg)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = borda()
            c.number_format = '0.00%'
        else:
            cel(ws.cell(ri, ci_lucro), "—", fundo, h_align="center")

    ws.column_dimensions["A"].width = 45
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 13
    for ci in range(4, len(colunas) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 13
    ws.freeze_panes = "D2"
    wb.save(arquivo_saida)

def gerar_excel_pedido(produtos_selecionados, fornecedor_nome, pasta_saida, apenas_produto_preco=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Pedido"
    colunas = ["Produto", "Preço Unitário (R$)"] if apenas_produto_preco else ["Produto", "Quant.", "Venda (R$)", "Preço Unitário (R$)"]
    for ci, titulo in enumerate(colunas, 1):
        cab(ws.cell(row=1, column=ci), titulo)
    ws.row_dimensions[1].height = 28
    for ri, prod in enumerate(produtos_selecionados, start=2):
        fundo = COR_LINHA_PAR if ri % 2 == 0 else "FFFFFF"
        cel(ws.cell(ri, 1), prod["nome"], fundo, bold=True)
        if apenas_produto_preco:
            cel(ws.cell(ri, 2), "", fundo, h_align="center")
        else:
            cel(ws.cell(ri, 2), prod.get("quantidade", "1"), fundo, h_align="center")
            cel(ws.cell(ri, 3), prod.get("venda") if prod.get("venda") is not None else "—", fundo, h_align="center", numero=True)
            cel(ws.cell(ri, 4), "", fundo, h_align="center")
    ws.column_dimensions["A"].width = 54
    if apenas_produto_preco:
        ws.column_dimensions["B"].width = 22
    else:
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 16
        ws.column_dimensions["D"].width = 22
    ws.freeze_panes = "A2"
    from datetime import date
    data_str = date.today().strftime("%d-%m-%Y")
    sufixo = f"_{fornecedor_nome.replace(' ', '_')}" if fornecedor_nome else "_Consolidado"
    nome_arquivo = f"Pedido{sufixo}_{data_str}.xlsx"
    caminho = Path(pasta_saida) / nome_arquivo
    wb.save(caminho)
    return caminho
