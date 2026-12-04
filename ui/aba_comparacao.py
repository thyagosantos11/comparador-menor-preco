"""Quote imports, offer comparison, pending suppliers, and winning orders."""

import re
from pathlib import Path
from tkinter import filedialog, messagebox
import customtkinter as ctk
import pandas as pd
from constants import AZUL_ESCURO, AZUL_MED, CINZA_BG, CINZA_BORDA, CINZA_CARD, TEXTO_CLARO, TEXTO_ESCURO, TEXTO_MEDIO, VERDE
from database.db import db_fornecedores, db_get_fornecedores_comparacao, db_save_quote, db_set_fornecedores_comparacao, get_conn
from core.comparador import limpar_preco
from core.exportador import gerar_excel_pedido


class ComparacaoMixin:
    def _build_aba_comparacao(self, parent):
        body = ctk.CTkFrame(parent, fg_color=CINZA_BG, corner_radius=0)
        body.pack(fill="both", expand=True, padx=18, pady=14)
        intro = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        intro.pack(fill="x", pady=(0,14))
        ctk.CTkLabel(intro, text="Etapas 2 e 3  ·  Receba preços e escolha os vencedores", font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=16, pady=(12,2))
        ctk.CTkLabel(intro, text="Importe a resposta de cada fornecedor. O app guarda os preços e prepara a comparação para você.", font=ctk.CTkFont(family="Segoe UI", size=12), text_color=TEXTO_MEDIO).pack(anchor="w", padx=16, pady=(0,12))

        cards = ctk.CTkFrame(body, fg_color="transparent")
        cards.pack(fill="x")
        steps = [
            ("01", "Importar preços", "Escolha a planilha e o fornecedor. Só entram os produtos do pedido atual.", "Selecionar planilha…", self._importar_cotacao, AZUL_MED),
            ("02", "Comparar ofertas", "Compara os produtos do pedido apenas com os fornecedores importados juntos.", "Gerar comparação…", self._comparar_historico, AZUL_ESCURO),
            ("03", "Criar pedidos", "Separe por fornecedor somente os produtos em que ele venceu.", "Pedidos vencedores…", self._gerar_pedidos_vencedores, VERDE),
        ]
        for index, (number, title, description, action, command, color) in enumerate(steps):
            card = ctk.CTkFrame(cards, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
            card.grid(row=0, column=index, sticky="nsew", padx=(0 if index == 0 else 6, 0 if index == 2 else 6), pady=4)
            ctk.CTkLabel(card, text=number, font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"), text_color=color, fg_color="#EEF3FB", corner_radius=16, width=38, height=32).pack(anchor="w", padx=14, pady=(14,8))
            ctk.CTkLabel(card, text=title, font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=14)
            ctk.CTkLabel(card, text=description, font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO, wraplength=280, justify="left", height=54).pack(anchor="w", fill="x", padx=14, pady=(5,12))
            ctk.CTkButton(card, text=action, height=38, fg_color=color, hover_color=AZUL_ESCURO if color != VERDE else "#0F6E56", corner_radius=8, command=command).pack(fill="x", padx=14, pady=(0,14))
        for col in range(3): cards.grid_columnconfigure(col, weight=1, uniform="steps")

        summary = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        summary.pack(fill="x", pady=(12,0))
        summary_head = ctk.CTkFrame(summary, fg_color="transparent")
        summary_head.pack(fill="x", padx=14, pady=(8,4))
        ctk.CTkLabel(summary_head, text="RESUMO DA COMPARAÇÃO", font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"), text_color=TEXTO_CLARO).pack(side="left", pady=4)
        ctk.CTkButton(summary_head, text="Limpar comparação", height=34, fg_color="#FDECEA", hover_color="#F7D7D2", text_color="#A32D2D", font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"), command=self._limpar_comparacao).pack(side="right", padx=(0,8))
        metrics = ctk.CTkFrame(summary, fg_color="transparent")
        metrics.pack(fill="x", padx=10, pady=(0,8))
        self._comparison_metrics = {}
        metric_defs = [
            ("quoted", "Produtos cotados", "—", AZUL_ESCURO),
            ("cost", "Custo estimado", "—", AZUL_ESCURO),
            ("savings", "Economia potencial", "—", VERDE),
            ("missing", "Sem cotação", "—", "#B45309"),
        ]
        for index, (key, label, value, color) in enumerate(metric_defs):
            card = ctk.CTkFrame(metrics, fg_color="#F3F7FB", corner_radius=9)
            card.grid(row=0, column=index, sticky="nsew", padx=4, pady=3)
            ctk.CTkLabel(card, text=label, font=ctk.CTkFont(family="Segoe UI", size=10), text_color=TEXTO_MEDIO).pack(anchor="w", padx=10, pady=(8,1))
            number = ctk.CTkLabel(card, text=value, font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"), text_color=color)
            number.pack(anchor="w", padx=10, pady=(0,8))
            self._comparison_metrics[key] = number
            metrics.grid_columnconfigure(index, weight=1, uniform="summary")
        self._comparison_winners = ctk.CTkLabel(summary, text="Gere uma comparação para ver os fornecedores vencedores por produto.", font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"), text_color=TEXTO_ESCURO, wraplength=1000, justify="left", anchor="w")
        self._comparison_winners.pack(anchor="w", fill="x", padx=14, pady=(0,11))

        status = ctk.CTkFrame(body, fg_color="#EAF1F8", corner_radius=10)
        status.pack(fill="x", pady=(14,0))
        ctk.CTkLabel(status, text="A planilha precisa conter Produto e Preço Unitário. Linhas de produtos fora do pedido atual são ignoradas. Importe cada fornecedor e depois compare.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO, wraplength=900, justify="left").pack(anchor="w", padx=14, pady=10)
        self._quote_status = ctk.CTkLabel(body, text="", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color=AZUL_ESCURO, wraplength=1050, justify="left", anchor="w")
        self._quote_status.pack(anchor="w", padx=3, pady=(10,0))
        self._update_quote_status()

    def _limpar_comparacao(self):
        self._ultimo_df = None
        self._ultimo_fornecedores = []
        self._pedido_comparison_df = None
        self._pedido_comparison_suppliers = []
        self._selecoes_comparadas = {}
        db_set_fornecedores_comparacao([])
        for metric in self._comparison_metrics.values(): metric.configure(text="—")
        self._comparison_winners.configure(text="Comparação limpa. Importe as novas cotações para começar outra rodada.")
        self._update_quote_status()
        self._planilha_mode_var.set("Comparação do pedido")
        self._render_planilha_grid([], [], "Comparação do pedido", None, [])
        self._planilha_status.configure(text="Comparação do pedido limpa. O histórico de preços foi preservado.")

    def _importar_cotacao(self):
        selecionados = {item["prod"]["nome"].strip().upper() for item in self._ped_sel.values()}
        if not selecionados:
            messagebox.showwarning("Pedido vazio", "Volte à aba 'Montar pedido' e selecione os produtos que deseja cotar.")
            return
        paths = list(filedialog.askopenfilenames(title="Selecione uma ou mais planilhas preenchidas", filetypes=[("Planilhas Excel", "*.xlsx *.xls")]))
        if not paths: return

        dlg = ctk.CTkToplevel(self)
        dlg.title("Revisar arquivos e fornecedores")
        dlg.geometry("820x590")
        dlg.minsize(680, 460)
        dlg.transient(self); dlg.grab_set()
        wrap = ctk.CTkFrame(dlg, fg_color=CINZA_BG); wrap.pack(fill="both", expand=True, padx=18, pady=16)
        ctk.CTkLabel(wrap, text="Confira os arquivos antes de importar", font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w")
        ctk.CTkLabel(wrap, text="Cada linha é uma planilha. Confirme o fornecedor. Os arquivos desta importação definem quem participará da próxima comparação; selecione juntos todos os fornecedores que deseja comparar.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO, wraplength=760, justify="left").pack(anchor="w", pady=(3,10))
        rows_frame = ctk.CTkScrollableFrame(wrap, fg_color=CINZA_CARD, corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        rows_frame.pack(fill="both", expand=True)
        rows = []

        def add_rows(new_paths):
            for path in new_paths:
                if any(item["path"].casefold() == str(path).casefold() for item in rows): continue
                row = ctk.CTkFrame(rows_frame, fg_color=CINZA_BG, corner_radius=8)
                row.pack(fill="x", padx=8, pady=5)
                details = ctk.CTkFrame(row, fg_color="transparent")
                details.pack(side="left", fill="x", expand=True, padx=10, pady=8)
                ctk.CTkLabel(details, text=Path(path).name, font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color=TEXTO_ESCURO, anchor="w").pack(fill="x")
                ctk.CTkLabel(details, text=str(path), font=ctk.CTkFont(family="Segoe UI", size=9), text_color=TEXTO_CLARO, anchor="w").pack(fill="x")
                entry = ctk.CTkEntry(row, placeholder_text="Nome do fornecedor", width=200, height=32)
                entry.pack(side="left", padx=8, pady=8)
                stem = Path(path).stem.casefold()
                guessed = next((f for f in db_fornecedores() if f["nome"].strip().casefold() in stem), None)
                if guessed: entry.insert(0, guessed["nome"])
                remove = ctk.CTkButton(row, text="Remover", width=70, height=30, fg_color="transparent", hover_color="#FDECEA", text_color="#C0392B", command=lambda r=row: remove_row(r))
                remove.pack(side="left", padx=(0,8))
                rows.append({"path":path,"row":row,"entry":entry})

        def remove_row(row):
            rows[:] = [item for item in rows if item["row"] is not row]
            row.destroy()

        add_rows(paths)
        controls = ctk.CTkFrame(wrap, fg_color="transparent"); controls.pack(fill="x", pady=(10,0))
        ctk.CTkButton(controls, text="＋ Adicionar outras planilhas", fg_color="#5A7A9A", hover_color=AZUL_ESCURO, command=lambda: add_rows(filedialog.askopenfilenames(title="Adicionar planilhas", filetypes=[("Planilhas Excel", "*.xlsx *.xls")]))).pack(side="left")

        def importar_todos():
            if not rows:
                messagebox.showwarning("Nenhum arquivo", "Adicione pelo menos uma planilha.", parent=dlg); return
            prepared = []
            try:
                for item in rows:
                    typed = item["entry"].get().strip()
                    if not typed:
                        raise ValueError(f"Informe o fornecedor para {Path(item['path']).name}.")
                    existing = next((f for f in db_fornecedores() if f["nome"].strip().casefold() == typed.casefold()), None)
                    supplier = existing["nome"] if existing else typed
                    df = pd.read_excel(item["path"]); df.columns = [str(c).strip().upper() for c in df.columns]
                    if "PRODUTO" not in df: raise ValueError(f"{Path(item['path']).name}: coluna Produto não encontrada.")
                    price_col = next((c for c in df.columns if "PREÇO" in c or "PRECO" in c), None)
                    if not price_col: raise ValueError(f"{Path(item['path']).name}: coluna Preço Unitário não encontrada.")
                    prepared.append({"path":item["path"],"supplier":supplier,"df":df,"price_col":price_col})
            except Exception as e:
                messagebox.showerror("Confira os arquivos", str(e), parent=dlg); return

            total = 0; updated = 0; added = 0; ignored = 0; rises = []; imported_files = []
            for batch in prepared:
                imported_files.append(f"{Path(batch['path']).name} — {batch['supplier']}")
                for _, record in batch["df"].iterrows():
                    name = str(record["PRODUTO"]).strip()
                    if not name or name.lower() == "nan": continue
                    if name.upper() not in selecionados:
                        ignored += 1; continue
                    price = limpar_preco(record[batch["price_col"]])
                    if pd.isna(price): continue
                    previous = db_save_quote(name, batch["supplier"], price); total += 1
                    if previous is None: added += 1
                    else:
                        updated += 1
                        if previous > 0 and price > previous * 1.2: rises.append(f"{name} ({batch['supplier']}): R$ {previous:.2f} → R$ {price:.2f}")
            participantes = list(dict.fromkeys(batch["supplier"] for batch in prepared))
            db_set_fornecedores_comparacao(participantes)
            self._atualizar_catalogo_completo()
            rise_text = "\n\nAumentos acima de 20%:\n" + "\n".join(rises) if rises else ""
            file_text = "\n".join(imported_files)
            messagebox.showinfo("Importação concluída", f"Arquivos importados:\n{file_text}\n\nParticipantes da próxima comparação: {', '.join(participantes)}\n{updated} preço(s) atualizados · {added} novo(s) · {ignored} linha(s) fora do pedido ignoradas.\nSó esses fornecedores entrarão na comparação; o histórico foi mantido.{rise_text}", parent=dlg)
            self._ultimo_df = None
            self._update_quote_status()
            self._refresh_history_selectors()
            dlg.destroy()

        ctk.CTkButton(controls, text="Importar cotações", height=38, fg_color=VERDE, hover_color="#0F6E56", command=importar_todos).pack(side="right")

    def _update_quote_status(self):
        if not hasattr(self, "_quote_status"): return
        ids = [item['prod']['id'] for item in self._ped_sel.values()]
        if not ids:
            self._quote_status.configure(text="Nenhum produto no pedido atual. Selecione os itens na etapa 1 para definir o que será cotado e comparado.")
            return
        marks = ",".join("?" for _ in ids)
        participantes = db_get_fornecedores_comparacao()
        status_sql = f"SELECT COUNT(DISTINCT c.produto_id) produtos,COUNT(DISTINCT c.fornecedor_id) fornecedores,COUNT(*) cotacoes FROM cotacoes c JOIN fornecedores f ON f.id=c.fornecedor_id WHERE c.produto_id IN ({marks})"
        params = ids[:]
        if participantes:
            supplier_marks = ",".join("?" for _ in participantes)
            status_sql += f" AND f.nome IN ({supplier_marks})"; params += participantes
        else:
            status_sql += " AND 1=0"
        with get_conn() as conn:
            row = conn.execute(status_sql, params).fetchone()
        participante_text = "; participantes: " + ", ".join(participantes) if participantes else "; importe arquivos para escolher os participantes"
        if not row["cotacoes"]:
            text = f"Pedido atual: {len(ids)} produto(s) selecionado(s) · sem preços dos participantes atuais"
        else:
            text = f"Pedido atual: {len(ids)} selecionado(s) · {row['produtos']} com preço · {row['fornecedores']} fornecedor(es) · {row['cotacoes']} cotações históricas"
        text += participante_text
        pendencias = self._get_quote_pendencias()
        if pendencias:
            text += " · Pendências: " + ", ".join(f"{supplier} ({len(names)})" for supplier,names in pendencias.items())
        self._quote_status.configure(text=text)

    def _get_quote_pendencias(self):
        selected = list(self._ped_sel.values())
        suppliers = db_get_fornecedores_comparacao()
        if not selected or not suppliers: return {}
        missing_by_supplier = {}
        with get_conn() as conn:
            for supplier in suppliers:
                row = conn.execute("SELECT id FROM fornecedores WHERE nome=?", (supplier,)).fetchone()
                if not row: missing_by_supplier[supplier] = [x['prod']['nome'] for x in selected]; continue
                missing = []
                for item in selected:
                    found = conn.execute("SELECT 1 FROM cotacoes WHERE produto_id=? AND fornecedor_id=? LIMIT 1", (item['prod']['id'],row['id'])).fetchone()
                    if not found: missing.append(item['prod']['nome'])
                if missing: missing_by_supplier[supplier] = missing
        return missing_by_supplier

    def _mostrar_pendencias(self):
        if not self._ped_sel:
            messagebox.showinfo("Pedido vazio", "Selecione os produtos do pedido para verificar as respostas."); return
        suppliers = db_get_fornecedores_comparacao()
        if not suppliers:
            messagebox.showinfo("Sem participantes", "Importe as planilhas dos fornecedores que participarão da comparação."); return
        missing = self._get_quote_pendencias()
        if not missing:
            messagebox.showinfo("Todas as cotações recebidas", "Todos os fornecedores participantes cotaram todos os produtos selecionados."); return
        lines=[]
        for supplier, names in missing.items():
            if len(names) == len(self._ped_sel): lines.append(f"{supplier}: ainda não respondeu")
            else: lines.append(f"{supplier}: faltam {len(names)} produto(s) — " + ", ".join(names[:5]) + ("…" if len(names)>5 else ""))
        messagebox.showinfo("Cotações pendentes", "\n".join(lines))

    def _update_comparison_summary(self, df, fornecedores):
        if not hasattr(self, "_comparison_metrics"): return
        totals=0.0; savings=0.0; quoted=0; winners={}
        for _,row in df.iterrows():
            winner=row.get("melhor_forn","—")
            if winner == "—" or pd.isna(row.get("menor_preco")): continue
            quoted += 1; winners[winner]=winners.get(winner,0)+1
            match=re.match(r"\s*(\d+(?:[.,]\d+)?)",str(row.get("quant","1")))
            quantity=float(match.group(1).replace(",",".")) if match else 1.0
            price=float(row["menor_preco"]); totals += price*quantity
            offers=sorted(float(row[f]) for f in fornecedores if pd.notna(row.get(f)))
            if len(offers)>1: savings += max(0.0,offers[1]-offers[0])*quantity
        missing=len(df)-quoted
        distribution=" · ".join(f"{name}: {count} item(ns)" for name,count in winners.items()) or "Nenhum fornecedor venceu produtos cotados"
        brl=lambda value: f"{value:,.2f}".replace(",","X").replace(".",",").replace("X",".")
        self._comparison_metrics["quoted"].configure(text=f"{quoted} de {len(df)}")
        self._comparison_metrics["cost"].configure(text=f"R$ {brl(totals)}")
        self._comparison_metrics["savings"].configure(text=f"R$ {brl(savings)}")
        self._comparison_metrics["missing"].configure(text=str(missing))
        self._comparison_winners.configure(text=f"Fornecedores vencedores  ·  {distribution}")

    def _gerar_pedidos_vencedores(self):
        if getattr(self, "_ultimo_df", None) is None:
            messagebox.showinfo("Sem comparação atualizada", "Importe as cotações e gere novamente a comparação antes de criar os pedidos."); return
        selecao_atual = {pid: item['qtd'].get() for pid,item in self._ped_sel.items()}
        if selecao_atual != getattr(self, "_selecoes_comparadas", {}):
            messagebox.showinfo("Atualize a comparação", "A lista ou as quantidades do pedido mudaram. Compare novamente antes de gerar os pedidos vencedores.")
            return
        pasta = filedialog.askdirectory(title="Pasta dos pedidos por fornecedor")
        if not pasta: return
        df = self._ultimo_df
        gerados = []
        for forn in self._ultimo_fornecedores:
            subset = df[df["melhor_forn"] == forn]
            if subset.empty: continue
            itens = [{"nome":r["produto"],"quantidade":r["quant"],"venda":r["venda"]} for _,r in subset.iterrows()]
            gerados.append(gerar_excel_pedido(itens, forn, pasta))
        messagebox.showinfo("Pedidos gerados", f"{len(gerados)} pedido(s) com os itens vencedores foram salvos em:\n{pasta}")
