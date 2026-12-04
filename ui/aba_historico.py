"""Historical price visualization and purchase comparison."""

from tkinter import filedialog, messagebox
import tkinter as tk
import customtkinter as ctk
import pandas as pd
from constants import CINZA_BG, CINZA_BORDA, CINZA_CARD, TEXTO_ESCURO, TEXTO_MEDIO
from database.db import db_fornecedores, db_get_fornecedores_comparacao, db_historico_precos, db_margem, db_produtos, get_conn
from core.comparador import calcular_menor


class HistoricoMixin:
    def _build_aba_historico(self, parent):
        body = ctk.CTkFrame(parent, fg_color=CINZA_BG)
        body.pack(fill="both", expand=True, padx=20, pady=16)
        intro = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        intro.pack(fill="x", pady=(0,12))
        ctk.CTkLabel(intro, text="Histórico visual de preços", font=ctk.CTkFont(family="Segoe UI", size=19, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=16, pady=(12,2))
        ctk.CTkLabel(intro, text="Veja como cada fornecedor mudou o preço ao longo das cotações importadas.", font=ctk.CTkFont(family="Segoe UI", size=12), text_color=TEXTO_MEDIO).pack(anchor="w", padx=16, pady=(0,12))
        filters = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        filters.pack(fill="x", pady=(0,10))
        ctk.CTkLabel(filters, text="Produto", font=ctk.CTkFont(size=11), text_color=TEXTO_MEDIO).pack(side="left", padx=(12,5), pady=10)
        self._history_product_var = tk.StringVar(value="")
        self._history_product_menu = ctk.CTkOptionMenu(filters, variable=self._history_product_var, values=["Nenhum produto"], width=300, command=lambda _: self._draw_price_history())
        self._history_product_menu.pack(side="left", padx=(0,12), pady=8)
        ctk.CTkLabel(filters, text="Fornecedor", font=ctk.CTkFont(size=11), text_color=TEXTO_MEDIO).pack(side="left", padx=(0,5), pady=10)
        self._history_supplier_var = tk.StringVar(value="Todos os fornecedores")
        self._history_supplier_menu = ctk.CTkOptionMenu(filters, variable=self._history_supplier_var, values=["Todos os fornecedores"], width=250, command=lambda _: self._draw_price_history())
        self._history_supplier_menu.pack(side="left", padx=(0,10), pady=8)
        ctk.CTkButton(filters, text="Atualizar gráfico", height=36, command=self._draw_price_history).pack(side="right", padx=10, pady=8)
        self._history_status = ctk.CTkLabel(body, text="", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO)
        self._history_status.pack(anchor="w", padx=4, pady=(0,6))
        chart = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        chart.pack(fill="both", expand=True)
        self._history_canvas = tk.Canvas(chart, background="#FFFFFF", highlightthickness=0, height=480)
        self._history_canvas.pack(fill="both", expand=True, padx=8, pady=8)
        self._history_canvas.bind("<Configure>", self._draw_price_history)
        self._refresh_history_selectors()

    def _refresh_history_selectors(self):
        if not hasattr(self, "_history_product_menu"): return
        products = [p["nome"] for p in db_produtos()]
        suppliers = ["Todos os fornecedores"] + [f["nome"] for f in db_fornecedores()]
        self._history_product_menu.configure(values=products or ["Nenhum produto"])
        self._history_supplier_menu.configure(values=suppliers)
        if self._history_product_var.get() not in products:
            self._history_product_var.set(products[0] if products else "Nenhum produto")
        if self._history_supplier_var.get() not in suppliers: self._history_supplier_var.set("Todos os fornecedores")
        self._draw_price_history()

    def _draw_price_history(self, event=None):
        if not hasattr(self, "_history_canvas"): return
        canvas = self._history_canvas; canvas.delete("all")
        width = max(canvas.winfo_width(), 500); height = max(canvas.winfo_height(), 360)
        product = self._history_product_var.get()
        if not product or product == "Nenhum produto":
            canvas.create_text(width/2,height/2,text="Cadastre produtos e importe cotações para ver o histórico.",fill=TEXTO_MEDIO,font=("Segoe UI",12))
            return
        rows = db_historico_precos(product, self._history_supplier_var.get())
        if not rows:
            canvas.create_text(width/2,height/2,text="Ainda não há cotações históricas para este produto e filtro.",fill=TEXTO_MEDIO,font=("Segoe UI",12))
            self._history_status.configure(text="Cada importação válida adiciona um novo ponto ao histórico.")
            return
        groups = {}
        for row in rows: groups.setdefault(row["fornecedor"], []).append(row)
        dates = sorted({row["data"] for row in rows})
        values = [float(row["preco"]) for row in rows]
        lo, hi = min(values), max(values)
        pad = max((hi-lo)*0.12, max(abs(hi),1)*0.04); lo=max(0,lo-pad); hi=hi+pad
        left,right,top,bottom=78,width-28,28,height-78
        plot_w=max(right-left,100); plot_h=max(bottom-top,100)
        for tick in range(5):
            y=bottom-plot_h*tick/4; val=lo+(hi-lo)*tick/4
            canvas.create_line(left,y,right,y,fill="#E5EAF1")
            canvas.create_text(left-10,y,text=f"R$ {val:.2f}",anchor="e",fill=TEXTO_MEDIO,font=("Segoe UI",9))
        ordinal={d:i for i,d in enumerate(dates)}
        for index,d in enumerate(dates):
            if len(dates)<=6 or index in {0,len(dates)-1} or index % max(1,len(dates)//5)==0:
                x=left+plot_w*(ordinal[d]/max(len(dates)-1,1))
                canvas.create_line(x,bottom,x,bottom+4,fill="#9AA9B8")
                canvas.create_text(x,bottom+18,text=d[5:10],fill=TEXTO_MEDIO,font=("Segoe UI",9))
        palette=["#2E75B6","#1D9E75","#9A62C7","#D07A2D","#D34F5F","#438C91","#7E8C36"]
        for series_index,(supplier,points) in enumerate(groups.items()):
            color=palette[series_index%len(palette)]; coords=[]
            for point in points:
                x=left+plot_w*(ordinal[point["data"]]/max(len(dates)-1,1))
                y=bottom-plot_h*((float(point["preco"])-lo)/(hi-lo or 1))
                coords.extend([x,y])
            if len(coords)>=4:
                for i in range(0,len(coords)-2,2): canvas.create_line(coords[i],coords[i+1],coords[i+2],coords[i+3],fill=color,width=2)
            for i in range(0,len(coords),2): canvas.create_oval(coords[i]-4,coords[i+1]-4,coords[i]+4,coords[i+1]+4,fill=color,outline="white",width=1)
        legend_y=height-24; legend_x=left
        for index,supplier in enumerate(groups):
            color=palette[index%len(palette)]
            canvas.create_line(legend_x,legend_y,legend_x+20,legend_y,fill=color,width=3)
            canvas.create_text(legend_x+25,legend_y,text=supplier,anchor="w",fill=TEXTO_ESCURO,font=("Segoe UI",9))
            legend_x += min(160, 44 + len(supplier)*7)
        self._history_status.configure(text=f"{product} · {len(rows)} cotação(ões) · {len(groups)} fornecedor(es) · {dates[0]} a {dates[-1]}")

    def _comparar_historico(self):
        selecionados = {item["prod"]["nome"].strip().upper(): item for item in self._ped_sel.values()}
        if not selecionados:
            messagebox.showwarning("Pedido vazio", "Selecione os produtos na aba 'Montar pedido' antes de comparar.")
            return
        product_ids = [item["prod"]["id"] for item in selecionados.values()]
        fornecedores = db_get_fornecedores_comparacao()
        if not fornecedores:
            messagebox.showwarning("Selecione os participantes", "Importe as planilhas dos fornecedores que devem participar juntos desta comparação.")
            return
        placeholders = ",".join("?" for _ in product_ids)
        supplier_marks = ",".join("?" for _ in fornecedores)
        with get_conn() as conn:
            quotes = conn.execute(f"""SELECT p.id produto_id,p.nome produto,p.venda,p.quant,f.nome fornecedor,c.preco,c.data
                FROM cotacoes c JOIN produtos p ON p.id=c.produto_id
                JOIN fornecedores f ON f.id=c.fornecedor_id
                WHERE p.id IN ({placeholders}) AND f.nome IN ({supplier_marks}) AND
                c.id=(SELECT c2.id FROM cotacoes c2 WHERE c2.produto_id=c.produto_id AND c2.fornecedor_id=c.fornecedor_id ORDER BY c2.data DESC,c2.id DESC LIMIT 1)
                ORDER BY p.nome""", product_ids + fornecedores).fetchall()
        if not quotes: messagebox.showinfo("Sem cotações", "Não há preços para os produtos deste pedido com os fornecedores participantes selecionados. Importe essas planilhas novamente."); return
        produtos = {
            item['prod']['nome']: {'produto':item['prod']['nome'],'quant':item['qtd'].get(),'venda':item['prod'].get('venda')}
            for item in selecionados.values()
        }
        for r in quotes:
            pedido_item = selecionados[r['produto'].upper()]
            produtos[pedido_item['prod']['nome']][r['fornecedor']] = r['preco']
        df = pd.DataFrame(list(produtos.values()))
        for f in fornecedores:
            if f not in df: df[f] = float('nan')
        df = calcular_menor(df, fornecedores)
        self._ultimo_df = df.copy()
        self._ultimo_fornecedores = fornecedores[:]
        self._pedido_comparison_df = df.copy()
        self._pedido_comparison_suppliers = fornecedores[:]
        self._selecoes_comparadas = {pid: item['qtd'].get() for pid,item in self._ped_sel.items()}
        self._update_comparison_summary(df, fornecedores)
        below = df[df["lucro_pct"].notna() & (df["lucro_pct"] < db_margem())]
        without_price = df[df["melhor_forn"] == "—"]
        alerts=[]
        if len(below): alerts.append(f"{len(below)} produto(s) estão abaixo da margem mínima de {db_margem():g}%")
        if len(without_price): alerts.append(f"{len(without_price)} produto(s) selecionado(s) ainda não têm preço de nenhum participante")
        if alerts: messagebox.showwarning("Atenção à compra", "\n".join(alerts))
        self._planilha_mode_var.set("Comparação do pedido")
        self._atualizar_visualizacao_planilha()
        self.tabview.set("Planilhas")
        self._planilha_status.configure(text="Comparação atualizada e aberta nesta aba. Use ‘Exportar Excel…’ se também precisar do arquivo.")
