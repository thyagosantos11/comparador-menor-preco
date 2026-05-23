from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from constants import COR_HEADER, COR_LINHA_PAR, COR_MENOR


# ── Helpers de estilo ─────────────────────────────────────────────────────────

def _borda(cor: str = "CCCCCC") -> Border:
    s = Side(style="thin", color=cor)
    return Border(left=s, right=s, top=s, bottom=s)


def _cab(cell, texto: str, cor_bg: str = COR_HEADER) -> None:
    cell.value = texto
    cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    cell.fill = PatternFill("solid", start_color=cor_bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = _borda("FFFFFF")


def _cel(
    cell,
    valor,
    cor_fundo: str,
    bold: bool = False,
    cor_fonte: str = "000000",
    h_align: str = "left",
    numero: bool = False,
) -> None:
    cell.value = valor
    cell.font = Font(bold=bold, name="Arial", size=10, color=cor_fonte)
    cell.fill = PatternFill("solid", start_color=cor_fundo)
    cell.alignment = Alignment(horizontal=h_align, vertical="center")
    cell.border = _borda()
    if numero and isinstance(valor, float) and not pd.isna(valor):
        cell.number_format = "R$ #,##0.00"


# ── Exportadores ──────────────────────────────────────────────────────────────

def gerar_excel_comparacao(
    df: pd.DataFrame, fornecedores: list[str], arquivo_saida: str
) -> None:
    """Gera o relatório comparativo de preços formatado."""
    df.to_excel(arquivo_saida, index=False)
    wb = load_workbook(arquivo_saida)
    ws = wb.active
    ws.title = "Menor Preço por Produto"
    ws.delete_rows(1, ws.max_row)

    colunas = (
        ["Produto", "Quant.", "Venda (R$)"]
        + [f.capitalize() for f in fornecedores]
        + ["Menor Preço", "Melhor Fornecedor", "% Lucro"]
    )
    for ci, titulo in enumerate(colunas, 1):
        _cab(ws.cell(row=1, column=ci), titulo)
    ws.row_dimensions[1].height = 30

    for ri, (_, row) in enumerate(df.iterrows(), start=2):
        fundo  = COR_LINHA_PAR if ri % 2 == 0 else "FFFFFF"
        menor  = row["menor_preco"]
        melhor = row["melhor_forn"]
        venda  = row["venda"]
        lucro  = row["lucro_pct"]

        _cel(ws.cell(ri, 1), row["produto"], fundo, bold=True)
        _cel(ws.cell(ri, 2), row["quant"], fundo, h_align="center")
        _cel(ws.cell(ri, 3), venda if pd.notna(venda) else "—", fundo, h_align="center", numero=True)

        for ci, forn in enumerate(fornecedores, start=4):
            preco   = row[forn]
            eh_min  = pd.notna(preco) and pd.notna(menor) and abs(preco - menor) < 0.001
            fg      = COR_MENOR if eh_min else fundo
            cor_txt = "276221" if eh_min else "000000"
            _cel(ws.cell(ri, ci), preco if pd.notna(preco) else "—",
                 fg, bold=eh_min, cor_fonte=cor_txt, h_align="center", numero=True)

        ci_menor = len(fornecedores) + 4
        _cel(ws.cell(ri, ci_menor), menor if pd.notna(menor) else "—",
             COR_MENOR, bold=True, cor_fonte="276221", h_align="center", numero=True)
        _cel(ws.cell(ri, ci_menor + 1),
             melhor.capitalize() if melhor != "—" else "—", fundo, h_align="center")

        ci_lucro = ci_menor + 2
        if pd.notna(lucro):
            cor_bg  = "FDECEA" if lucro < 20 else "C6EFCE"
            cor_txt = "A32D2D" if lucro < 20 else "276221"
            c = ws.cell(ri, ci_lucro)
            c.value          = lucro / 100
            c.font           = Font(bold=True, name="Arial", size=10, color=cor_txt)
            c.fill           = PatternFill("solid", start_color=cor_bg)
            c.alignment      = Alignment(horizontal="center", vertical="center")
            c.border         = _borda()
            c.number_format  = "0.00%"
        else:
            _cel(ws.cell(ri, ci_lucro), "—", fundo, h_align="center")

    ws.column_dimensions["A"].width = 45
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 13
    for ci in range(4, len(colunas) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 13
    ws.freeze_panes = "D2"
    wb.save(arquivo_saida)


def gerar_excel_pedido(
    produtos: list[dict], fornecedor_nome: str, pasta_saida: str
) -> Path:
    """Gera a planilha de pedido para um fornecedor com coluna de preço em branco."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Pedido"

    colunas = ["Produto", "Unidade", "Quantidade", "Preço Unitário (R$)", "Observações"]
    for ci, titulo in enumerate(colunas, 1):
        _cab(ws.cell(row=1, column=ci), titulo)
    ws.row_dimensions[1].height = 28

    for ri, prod in enumerate(produtos, start=2):
        fundo = COR_LINHA_PAR if ri % 2 == 0 else "FFFFFF"
        _cel(ws.cell(ri, 1), prod["nome"],       fundo, bold=True)
        _cel(ws.cell(ri, 2), prod["unidade"],    fundo, h_align="center")
        _cel(ws.cell(ri, 3), prod["quantidade"], fundo, h_align="center")
        _cel(ws.cell(ri, 4), "",                 fundo, h_align="center")
        _cel(ws.cell(ri, 5), "",                 fundo)

    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 25
    ws.freeze_panes = "A2"

    data_str    = date.today().strftime("%d-%m-%Y")
    nome_arquivo = f"Pedido_{fornecedor_nome.replace(' ', '_')}_{data_str}.xlsx"
    caminho      = Path(pasta_saida) / nome_arquivo
    wb.save(caminho)
    return caminho
