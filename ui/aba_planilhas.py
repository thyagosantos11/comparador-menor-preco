"""In-app spreadsheet views and inline editing."""

from tkinter import filedialog, messagebox
import tkinter as tk
from tkinter import ttk
import customtkinter as ctk
import pandas as pd
from openpyxl import Workbook, load_workbook
from constants import AZUL_ESCURO, CINZA_BG, CINZA_BORDA, CINZA_CARD, COR_LINHA_PAR, TEXTO_ESCURO, TEXTO_MEDIO
from database.db import db_fornecedores_unicos, db_margem, db_precos_recentes_catalogo, db_produto_por_nome, db_produtos, db_save_produto, db_save_quote
from core.comparador import calcular_menor, limpar_preco
from core.exportador import cab, cel, gerar_excel_comparacao


class PlanilhasMixin:
    def _atualizar_catalogo_completo(self, abrir_aba=False):
        products = db_produtos()
        suppliers = db_fornecedores_unicos()
        if not products:
            self._catalog_comparison_df = None
        else:
            latest_prices = db_precos_recentes_catalogo()
            rows=[]
            for product in products:
                row={"produto":product["nome"],"quant":product.get("quant","1"),"venda":product.get("venda")}
                row.update({supplier:float("nan") for supplier in suppliers})
                row.update(latest_prices.get(product["nome"], {}))
                rows.append(row)
            df=calcular_menor(pd.DataFrame(rows),suppliers) if suppliers else pd.DataFrame(rows)
            if not suppliers:
                df["menor_preco"] = float("nan"); df["melhor_forn"] = "—"; df["lucro_pct"] = float("nan")
            self._catalog_comparison_df = df.copy()
        self._catalog_comparison_suppliers = suppliers[:]
        if abrir_aba:
            self._planilha_mode_var.set("Catálogo completo")
            self.tabview.set("Planilhas")
        if self._planilha_mode_var.get() == "Catálogo completo":
            self._atualizar_visualizacao_planilha()
        if hasattr(self, "_planilha_status"):
            if products:
                self._planilha_status.configure(text=f"Catálogo completo atualizado · {len(products)} produto(s) · {len(suppliers)} fornecedor(es).")
            else:
                self._planilha_status.configure(text="O catálogo está vazio. Cadastre ou importe produtos para preencher esta visualização.")

    def _build_aba_planilhas(self, parent):
        body = ctk.CTkFrame(parent, fg_color=CINZA_BG)
        body.pack(fill="both", expand=True, padx=18, pady=14)
        ctk.CTkLabel(body, text="Planilhas no aplicativo", font=ctk.CTkFont(family="Segoe UI", size=20, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=4)
        ctk.CTkLabel(body, text="Edite direto na grade: dê duplo clique em produto, quantidade, venda ou preço do fornecedor. Menor preço, vencedor e lucro são recalculados.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO).pack(anchor="w", padx=4, pady=(2,10))
        controls = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        controls.pack(fill="x", pady=(0,8))
        ctk.CTkLabel(controls, text="Visualização", font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"), text_color=TEXTO_MEDIO).pack(side="left", padx=(10,6), pady=8)
        self._planilha_mode_var = tk.StringVar(value="Catálogo completo")
        self._planilha_mode_menu = ctk.CTkOptionMenu(controls, variable=self._planilha_mode_var,
            values=["Comparação do pedido", "Catálogo completo", "Cotação para fornecedor", "Pedidos vencedores"],
            width=240, command=self._atualizar_visualizacao_planilha)
        self._planilha_mode_menu.pack(side="left", padx=(0,8), pady=7)
        self._planilha_supplier_var = tk.StringVar(value="Todos os fornecedores")
        self._planilha_supplier_menu = ctk.CTkOptionMenu(controls, variable=self._planilha_supplier_var,
            values=["Todos os fornecedores"], width=210, command=self._atualizar_visualizacao_planilha)
        self._planilha_supplier_menu.pack_forget()
        ctk.CTkButton(controls, text="Atualizar", height=34, command=self._atualizar_visualizacao_planilha).pack(side="left", padx=4, pady=7)
        ctk.CTkButton(controls, text="Exportar Excel…", height=34, fg_color=AZUL_ESCURO, command=self._exportar_visualizacao_planilha).pack(side="right", padx=9, pady=7)

        table = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        table.pack(fill="both", expand=True)
        self._planilha_header = tk.Canvas(table, height=38, bg="#1F4E78", highlightthickness=0)
        self._planilha_canvas = tk.Canvas(table, bg="#FFFFFF", highlightthickness=0)
        yscroll = ttk.Scrollbar(table, orient="vertical", command=self._planilha_canvas.yview)
        xscroll = ttk.Scrollbar(table, orient="horizontal", command=self._planilha_xview)
        self._planilha_canvas.configure(yscrollcommand=yscroll.set)
        self._planilha_header.grid(row=0, column=0, sticky="ew", padx=(7,0), pady=(7,0))
        self._planilha_canvas.grid(row=1, column=0, sticky="nsew", padx=(7,0))
        yscroll.grid(row=1, column=1, sticky="ns", padx=(0,7))
        xscroll.grid(row=2, column=0, sticky="ew", padx=(7,0), pady=(0,7))
        self._planilha_xscrollbar = xscroll
        self._planilha_canvas.configure(xscrollcommand=self._set_planilha_xscroll)
        table.grid_rowconfigure(1, weight=1); table.grid_columnconfigure(0, weight=1)
        self._planilha_canvas.bind("<Configure>", self._draw_planilha_canvas)
        self._planilha_canvas.bind("<Double-Button-1>", self._editar_celula_planilha)
        self._planilha_canvas.bind("<MouseWheel>", lambda e: self._planilha_canvas.yview_scroll(int(-e.delta/120), "units"))
        self._planilha_status = ctk.CTkLabel(body, text="Escolha uma visualização para conferir os dados.", font=ctk.CTkFont(family="Segoe UI", size=10), text_color=TEXTO_MEDIO, anchor="w")
        self._planilha_status.pack(fill="x", padx=4, pady=(7,0))
        self._preview_kind = None
        self._preview_df = None
        self._preview_suppliers = []
        self._preview_columns = []
        self._preview_rows = []
        self._planilha_editor = None

    def _atualizar_visualizacao_planilha(self, value=None):
        mode = self._planilha_mode_var.get()
        specs = []
        rows = []
        df = None
        suppliers = []
        kind = mode
        if mode == "Comparação do pedido":
            df = getattr(self, "_pedido_comparison_df", None)
            suppliers = getattr(self, "_pedido_comparison_suppliers", [])
        elif mode == "Catálogo completo":
            df = getattr(self, "_catalog_comparison_df", None)
            suppliers = getattr(self, "_catalog_comparison_suppliers", [])
        elif mode == "Pedidos vencedores":
            df = getattr(self, "_pedido_comparison_df", None)
            suppliers = getattr(self, "_pedido_comparison_suppliers", [])
            winners = [str(x) for x in df["melhor_forn"].dropna().unique() if str(x) != "—"] if df is not None else []
            values = ["Todos os fornecedores"] + winners
            self._planilha_supplier_menu.configure(values=values)
            if self._planilha_supplier_var.get() not in values: self._planilha_supplier_var.set("Todos os fornecedores")
            if not self._planilha_supplier_menu.winfo_manager(): self._planilha_supplier_menu.pack(side="left", padx=(0,8), pady=7)
            if df is not None:
                df = df[df["melhor_forn"].isin(winners)].copy()
                selected = self._planilha_supplier_var.get()
                if selected != "Todos os fornecedores": df = df[df["melhor_forn"] == selected].copy()
        else:
            quote_items = getattr(self, "_planilha_quote_items", None)
            if not quote_items:
                quote_items = [item["prod"]["nome"] for item in getattr(self, "_ped_sel", {}).values()]
            specs = [("produto", "Produto"), ("preco", "Preço Unitário (R$)")]
            rows = [{"produto": name, "preco": ""} for name in quote_items]
            if self._planilha_supplier_menu.winfo_manager(): self._planilha_supplier_menu.pack_forget()
            self._render_planilha_grid(specs, rows, kind, None, [])
            self._planilha_status.configure(text=f"Cotação para fornecedor · {len(rows)} produto(s) · somente Produto e Preço Unitário.")
            return
        if mode != "Pedidos vencedores" and self._planilha_supplier_menu.winfo_manager(): self._planilha_supplier_menu.pack_forget()
        if df is None:
            self._render_planilha_grid([], [], kind, None, [])
            if mode == "Cotação para fornecedor":
                self._planilha_status.configure(text="A cotação mostrará somente Produto e Preço Unitário.")
            else:
                self._planilha_status.configure(text="Ainda não há dados para esta visualização. Gere ou atualize uma comparação primeiro.")
            return
        specs = [("produto", "Produto"), ("quant", "Quant."), ("venda", "Venda (R$)")]
        specs.extend((supplier, supplier) for supplier in suppliers)
        specs.extend([("menor_preco", "Menor Preço"), ("melhor_forn", "Melhor Fornecedor"), ("lucro_pct", "% Lucro")])
        rows = [{key: row.get(key) for key, _ in specs} for _, row in df.iterrows()]
        self._render_planilha_grid(specs, rows, kind, df, suppliers)
        self._planilha_status.configure(text=f"{mode} · {len(rows)} produto(s) · {len(suppliers)} fornecedor(es). Use as barras de rolagem para navegar pela planilha.")

    def _render_planilha_grid(self, specs, rows, kind, df, suppliers):
        self._preview_kind, self._preview_df, self._preview_suppliers = kind, df, suppliers[:]
        self._preview_columns, self._preview_rows = specs, rows
        self._draw_planilha_canvas()

    def _editar_celula_planilha(self, event):
        if self._planilha_editor is not None:
            return
        canvas = self._planilha_canvas
        row_height = 34
        y = canvas.canvasy(event.y)
        row_index = int(y // row_height)
        if row_index < 0 or row_index >= len(self._preview_rows): return
        widths = [370 if title == "Produto" else 105 if title == "Quant." else 135 if title == "Venda (R$)" else 145 if title == "Menor Preço" else 185 if title == "Melhor Fornecedor" else 105 if title == "% Lucro" else 220 if title == "Preço Unitário (R$)" else 132 for _, title in self._preview_columns]
        x = canvas.canvasx(event.x)
        left = 0
        col_index = None
        for i, width in enumerate(widths):
            if left <= x < left + width:
                col_index = i; break
            left += width
        if col_index is None: return
        key, title = self._preview_columns[col_index]
        is_quote = key in self._preview_suppliers
        if title not in ("Produto", "Quant.", "Venda (R$)") and not is_quote:
            self._planilha_status.configure(text="Essa coluna é calculada automaticamente e não pode ser editada.")
            return
        row = self._preview_rows[row_index]
        old = row.get(key)
        initial = "" if old is None or (isinstance(old, float) and pd.isna(old)) else str(old)
        editor = tk.Entry(canvas, font=("Segoe UI", 10), relief="solid", bd=1)
        self._planilha_editor = editor
        editor.insert(0, initial)
        editor.select_range(0, "end")
        editor.focus_set()
        editor_id = canvas.create_window(left + widths[col_index]/2, row_index*row_height + row_height/2, window=editor, width=max(widths[col_index]-8, 60), height=row_height-6)
        finished = {"value": False}
        def close(commit):
            if finished["value"]: return
            finished["value"] = True
            value = editor.get().strip()
            canvas.delete(editor_id)
            editor.destroy()
            self._planilha_editor = None
            if commit and value != initial:
                self._salvar_edicao_planilha(row_index, key, title, value)
        editor.bind("<Return>", lambda _e: (close(True), "break")[1])
        editor.bind("<Escape>", lambda _e: (close(False), "break")[1])
        editor.bind("<FocusOut>", lambda _e: close(True))

    def _salvar_edicao_planilha(self, row_index, key, title, value):
        row = self._preview_rows[row_index]
        name = str(row.get("produto", "")).strip()
        product = db_produto_por_nome(name)
        if not product:
            self._planilha_status.configure(text="Não foi possível localizar o produto no banco de dados.")
            return
        try:
            if title == "Produto":
                if not value: raise ValueError("O nome do produto não pode ficar vazio.")
                db_save_produto(value, product.get("venda"), product.get("categoria", ""), product["id"], product.get("quant", "1"))
                row["produto"] = value.strip().upper()
                if self._preview_df is not None:
                    self._preview_df.loc[self._preview_df["produto"] == name, "produto"] = value.strip().upper()
                if hasattr(self, "_pedido_comparison_df") and self._pedido_comparison_df is not None:
                    self._pedido_comparison_df.loc[self._pedido_comparison_df["produto"] == name, "produto"] = value.strip().upper()
                if hasattr(self, "_ultimo_df") and self._ultimo_df is not None:
                    self._ultimo_df.loc[self._ultimo_df["produto"] == name, "produto"] = value.strip().upper()
                for item in getattr(self, "_ped_sel", {}).values():
                    if item["prod"]["id"] == product["id"]:
                        item["prod"]["nome"] = value.strip().upper()
            elif title == "Quant.":
                if not value: raise ValueError("Informe a quantidade.")
                db_save_produto(product["nome"], product.get("venda"), product.get("categoria", ""), product["id"], value)
                row["quant"] = value
                for pid, item in getattr(self, "_ped_sel", {}).items():
                    if item["prod"]["id"] == product["id"]:
                        item["qtd"].set(value)
                self._save_draft()
                if self._preview_df is not None: self._preview_df.loc[self._preview_df["produto"] == name, "quant"] = value
                if getattr(self, "_pedido_comparison_df", None) is not None: self._pedido_comparison_df.loc[self._pedido_comparison_df["produto"] == name, "quant"] = value
                if getattr(self, "_ultimo_df", None) is not None: self._ultimo_df.loc[self._ultimo_df["produto"] == name, "quant"] = value
                if getattr(self, "_selecoes_comparadas", None) is not None:
                    for pid, item in getattr(self, "_ped_sel", {}).items():
                        if item["prod"]["id"] == product["id"]: self._selecoes_comparadas[pid] = value
            elif title == "Venda (R$)":
                price = None if not value else limpar_preco(value)
                if value and pd.isna(price): raise ValueError("Digite um preço válido, por exemplo 12,50.")
                db_save_produto(product["nome"], price, product.get("categoria", ""), product["id"], product.get("quant", "1"))
                row["venda"] = price
                for df in (self._preview_df, getattr(self, "_pedido_comparison_df", None), getattr(self, "_ultimo_df", None)):
                    if df is not None: df.loc[df["produto"] == name, "venda"] = price
            else:
                price = limpar_preco(value)
                if pd.isna(price) or float(price) <= 0: raise ValueError("Informe um preço maior que zero.")
                db_save_quote(name, key, price)
                row[key] = float(price)
                for df in (self._preview_df, getattr(self, "_pedido_comparison_df", None), getattr(self, "_ultimo_df", None)):
                    if df is not None: df.loc[df["produto"] == name, key] = float(price)
            if self._preview_df is not None and self._preview_suppliers:
                self._preview_df = calcular_menor(self._preview_df, self._preview_suppliers)
                if getattr(self, "_pedido_comparison_df", None) is not None and self._preview_kind in ("Comparação do pedido", "Pedidos vencedores"):
                    self._pedido_comparison_df = calcular_menor(self._preview_df.copy(), self._preview_suppliers)
                    self._ultimo_df = self._pedido_comparison_df.copy()
                    self._update_comparison_summary(self._pedido_comparison_df, self._preview_suppliers)
            if title == "Produto":
                self._refresh_categories()
                self._render_ped_atual()
            self._atualizar_catalogo_completo()
            self._atualizar_visualizacao_planilha()
            self._planilha_status.configure(text=f"{title} atualizado e salvo.")
        except Exception as exc:
            messagebox.showerror("Não foi possível salvar", str(exc))
            self._atualizar_visualizacao_planilha()

    def _planilha_xview(self, *args):
        self._planilha_canvas.xview(*args)
        self._planilha_header.xview(*args)
        self._planilha_header.xview_moveto(self._planilha_canvas.xview()[0])

    def _set_planilha_xscroll(self, first, last):
        self._planilha_xscrollbar.set(first, last)
        self._planilha_header.xview_moveto(first)

    def _draw_planilha_canvas(self, event=None):
        if not hasattr(self, "_planilha_canvas"): return
        canvas, header = self._planilha_canvas, self._planilha_header
        row_height, header_height = 34, 38
        widths = []
        for _, title in self._preview_columns:
            if title == "Produto": widths.append(370)
            elif title == "Quant.": widths.append(105)
            elif title == "Venda (R$)": widths.append(135)
            elif title == "Menor Preço": widths.append(145)
            elif title == "Melhor Fornecedor": widths.append(185)
            elif title == "% Lucro": widths.append(105)
            elif title == "Preço Unitário (R$)": widths.append(220)
            else: widths.append(132)
        if not widths: widths = [900]
        total_width = sum(widths)
        header.configure(scrollregion=(0,0,total_width,header_height))
        header.delete("all"); canvas.delete("all")
        if not self._preview_columns:
            header.create_text(14,header_height/2,text="Pré-visualização da planilha",anchor="w",fill="white",font=("Segoe UI",10,"bold"))
            canvas.create_text(14,22,text="Os dados aparecerão aqui após gerar uma comparação ou montar um pedido.",anchor="w",fill=TEXTO_MEDIO,font=("Segoe UI",11))
            canvas.configure(scrollregion=(0,0,total_width,60))
            return
        x = 0
        for ((_, title), width) in zip(self._preview_columns, widths):
            header.create_rectangle(x,0,x+width,header_height,fill="#1F4E78",outline="#FFFFFF",width=1)
            header.create_text(x+width/2,header_height/2,text=title,fill="#FFFFFF",font=("Segoe UI",10,"bold"),anchor="center")
            x += width
        for row_index, row in enumerate(self._preview_rows):
            y = row_index * row_height
            base_fill = "#EAF1F8" if row_index % 2 else "#FFFFFF"
            winner = str(row.get("melhor_forn", "—"))
            try:
                min_price = float(row.get("menor_preco"))
                if pd.isna(min_price): min_price = None
            except (TypeError,ValueError): min_price = None
            try:
                profit = float(row.get("lucro_pct"))
                if pd.isna(profit): profit = None
            except (TypeError,ValueError): profit = None
            x = 0
            for ((key,title), width) in zip(self._preview_columns, widths):
                value = row.get(key)
                fill, text_color, bold = base_fill, TEXTO_ESCURO, (title == "Produto")
                if title in self._preview_suppliers and title == winner and value is not None and not pd.isna(value):
                    fill, text_color, bold = "#C6EFCE", "#276221", True
                elif title == "Menor Preço" and min_price is not None:
                    fill, text_color, bold = "#C6EFCE", "#276221", True
                elif title == "Melhor Fornecedor" and winner not in ("—", "nan", "None"):
                    text_color, bold = "#276221", True
                elif title == "% Lucro" and profit is not None:
                    fill, text_color, bold = ("#FDECEA", "#A32D2D", True) if profit < db_margem() else ("#E2F0D9", "#276221", True)
                display = self._format_grid_value(title,value)
                canvas.create_rectangle(x,y,x+width,y+row_height,fill=fill,outline="#C8D1DC",width=1)
                anchor = "w" if title == "Produto" else "center"
                text_x = x+9 if anchor == "w" else x+width/2
                canvas.create_text(text_x,y+row_height/2,text=display,fill=text_color,font=("Segoe UI",10,"bold" if bold else "normal"),anchor=anchor)
                x += width
        content_height = max(row_height, len(self._preview_rows)*row_height)
        canvas.configure(scrollregion=(0,0,total_width,content_height))
        canvas.xview_moveto(0); header.xview_moveto(0)

    def _format_grid_value(self, title, value):
        if value is None or (isinstance(value, float) and pd.isna(value)): return "—"
        if title == "% Lucro":
            try: return f"{float(value):.2f}%".replace(".", ",")
            except (TypeError, ValueError): return str(value)
        if title in ("Venda (R$)", "Menor Preço", "Preço Unitário (R$)") or title in self._preview_suppliers:
            try: return "—" if pd.isna(value) else f"R$ {float(value):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            except (TypeError, ValueError): return str(value) if str(value) else ""
        return str(value)

    def _exportar_visualizacao_planilha(self):
        if not self._preview_columns:
            messagebox.showinfo("Sem planilha", "Escolha uma visualização que tenha dados antes de exportar.")
            return
        path = filedialog.asksaveasfilename(title="Exportar visualização", defaultextension=".xlsx", initialfile="visualizacao_planilha.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path: return
        if self._preview_df is not None:
            gerar_excel_comparacao(self._preview_df, self._preview_suppliers, path)
        else:
            wb = Workbook(); ws = wb.active; ws.title = "Cotação"
            for ci, (_, title) in enumerate(self._preview_columns, start=1): cab(ws.cell(1,ci), title)
            for ri, row in enumerate(self._preview_rows, start=2):
                fill = COR_LINHA_PAR if ri % 2 == 0 else "FFFFFF"
                for ci, (key, title) in enumerate(self._preview_columns, start=1):
                    cel(ws.cell(ri,ci), row.get(key, ""), fill, bold=(ci==1), h_align="left" if ci==1 else "center")
            ws.column_dimensions["A"].width=54; ws.column_dimensions["B"].width=22; ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            wb.save(path)
        messagebox.showinfo("Exportação concluída", f"A planilha foi salva em:\n{path}")
