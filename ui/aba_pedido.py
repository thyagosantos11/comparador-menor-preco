"""Order creation, product catalog editing, quote-sheet sharing, and order drafts."""

import re
import sqlite3
import os
import sys
import urllib.parse
from pathlib import Path
from tkinter import filedialog, messagebox
import tkinter as tk
from tkinter import ttk
import customtkinter as ctk
import pandas as pd
from constants import AZUL_ESCURO, AZUL_MED, CINZA_BG, CINZA_BORDA, CINZA_CARD, TEXTO_CLARO, TEXTO_ESCURO, TEXTO_MEDIO, VERDE
from database.db import db_categorias, db_fornecedores, db_importar_excel, db_load_draft, db_load_model, db_model_names, db_produtos, db_remove_produto, db_save_draft, db_save_model, db_save_produto, init_db
from core.comparador import limpar_preco
from core.exportador import gerar_excel_pedido


class PedidoMixin:
    def _build_aba_pedido(self, parent):
        # Estado: produtos selecionados para o pedido {id: {prod, qtd_var}}
        self._ped_sel   = {}
        self._busca_job = None          # debounce timer id
        self._todos_prods = []          # cache local para evitar queries a cada tecla

        init_db()

        # ── Layout principal: esquerdo (banco) | direito (pedido) ──
        intro = ctk.CTkFrame(parent, fg_color=CINZA_CARD, corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        intro.pack(fill="x", pady=(0,10))
        ctk.CTkLabel(intro, text="Monte sua lista de compra", font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=14, pady=9)

        paned = tk.PanedWindow(parent, orient=tk.HORIZONTAL, bg=CINZA_BG,
                               sashwidth=6, sashrelief="flat")
        paned.pack(fill="both", expand=True)

        left  = ctk.CTkFrame(paned, fg_color=CINZA_BG)
        right = ctk.CTkFrame(paned, fg_color=CINZA_BG)
        paned.add(left,  minsize=440)
        paned.add(right, minsize=340)

        # ══════════════ PAINEL ESQUERDO ══════════════
        # Toolbar
        tb = ctk.CTkFrame(left, fg_color=CINZA_CARD, corner_radius=10,
                          border_width=1, border_color=CINZA_BORDA)
        tb.pack(fill="x", pady=(0, 6))
        tbi = ctk.CTkFrame(tb, fg_color="transparent")
        tbi.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(tbi, text="Catálogo  ·  dê duplo clique para adicionar",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=TEXTO_ESCURO).pack(side="left")
        ctk.CTkButton(tbi, text="Importar catálogo", width=148, height=36,
            fg_color=AZUL_ESCURO, hover_color=AZUL_MED, corner_radius=7,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self._importar_excel).pack(side="right", padx=(4,0))
        ctk.CTkButton(tbi, text="＋ Novo produto", width=130, height=36,
            fg_color="#5A7A9A", hover_color="#4A6A8A", corner_radius=7,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self._dialog_add_produto).pack(side="right", padx=(4,0))

        # Busca com debounce — não consulta o DB a cada tecla
        busca_frame = ctk.CTkFrame(left, fg_color=CINZA_CARD, corner_radius=10,
                                   border_width=1, border_color=CINZA_BORDA)
        busca_frame.pack(fill="x", pady=(0, 6))
        self._busca_var = tk.StringVar()
        self._busca_var.trace_add("write", self._busca_changed)
        self._cat_filter_var = tk.StringVar(value="Todas as categorias")
        self._cat_filter = ctk.CTkOptionMenu(busca_frame, variable=self._cat_filter_var, values=["Todas as categorias"] + db_categorias(), width=190, height=34, font=ctk.CTkFont(family="Segoe UI", size=11), command=self._category_filter_changed)
        self._cat_filter.pack(side="right", padx=(0,6), pady=3)
        ctk.CTkEntry(busca_frame, textvariable=self._busca_var,
            placeholder_text="Digite o nome do produto para buscar",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            border_width=0, fg_color="transparent", height=34
        ).pack(side="left", fill="x", expand=True, padx=10, pady=3)

        # Treeview virtualizado — renderiza qualquer quantidade de linhas
        tree_frame = ctk.CTkFrame(left, fg_color=CINZA_CARD, corner_radius=10,
                                  border_width=1, border_color=CINZA_BORDA)
        tree_frame.pack(fill="both", expand=True, pady=(0, 0))

        style = ttk.Style()
        style.theme_use("default")
        style.configure("Pedido.Treeview",
            background=CINZA_CARD,
            fieldbackground=CINZA_CARD,
            foreground=TEXTO_ESCURO,
            rowheight=36,
            font=("Segoe UI", 12),
            borderwidth=0,
        )
        style.configure("Pedido.Treeview.Heading",
            background=AZUL_ESCURO,
            foreground="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
        )
        style.map("Pedido.Treeview",
            background=[("selected", "#D0E4F7")],
            foreground=[("selected", TEXTO_ESCURO)],
        )
        style.configure("Pedido.Treeview", rowheight=36)

        self._tree = ttk.Treeview(tree_frame, columns=("nome","categoria","venda"),
                                   show="headings", style="Pedido.Treeview",
                                   selectmode="browse")
        self._tree.heading("nome",    text="Produto")
        self._tree.heading("categoria", text="Categoria")
        self._tree.heading("venda",   text="Venda R$")
        self._tree.column("nome",    width=300, stretch=True)
        self._tree.column("categoria", width=100, stretch=False, anchor="center")
        self._tree.column("venda",   width=80,  stretch=False, anchor="center")

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        self._tree.pack(side="left", fill="both", expand=True, padx=(6,0), pady=6)
        vsb.pack(side="right", fill="y", pady=6, padx=(0,4))

        # Tag para linhas já adicionadas ao pedido
        self._tree.tag_configure("sel_ped", background="#D6EAF8", foreground=AZUL_ESCURO)

        self._tree.bind("<Double-1>",       self._tree_double_click)
        self._tree.bind("<Return>",         self._tree_double_click)
        self._tree.bind("<Delete>",         self._tree_delete_key)
        self._tree.bind("<Button-3>",       self._tree_right_click)
        self._tree.bind("<<TreeviewSelect>>", self._selection_changed)

        # Menu de contexto
        self._ctx_menu = tk.Menu(self, tearoff=0)
        self._ctx_menu.add_command(label="✏️  Editar produto", command=lambda: self._dialog_add_produto(self._selected_prod()) if self._selected_prod() else None)
        self._ctx_menu.add_command(label="➕  Adicionar ao pedido", command=self._ctx_add_pedido)
        self._ctx_menu.add_command(label="🗑  Remover do banco",    command=self._ctx_del_banco)

        # ══════════════ PAINEL DIREITO ══════════════
        ped_hdr = ctk.CTkFrame(right, fg_color=CINZA_CARD, corner_radius=10,
                               border_width=1, border_color=CINZA_BORDA)
        ped_hdr.pack(fill="x", pady=(0,6))
        phi = ctk.CTkFrame(ped_hdr, fg_color="transparent")
        phi.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(phi, text="Seu pedido",
            font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
            text_color=TEXTO_ESCURO).pack(side="left")
        ctk.CTkButton(phi, text="Esvaziar pedido", width=128, height=34,
            fg_color="transparent", hover_color="#FDECEA",
            text_color="#C0392B", corner_radius=6,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self._limpar_pedido).pack(side="right")
        self._models_toggle = ctk.CTkButton(phi, text="Modelos ▾", width=104, height=32,
            fg_color="#EAF0F7", hover_color="#DCE8F4", text_color=AZUL_ESCURO,
            corner_radius=7, font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            command=self._toggle_model_controls)
        self._models_toggle.pack(side="right", padx=(0,8))
        ctk.CTkLabel(ped_hdr, text="O rascunho é salvo automaticamente neste computador.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO).pack(anchor="w", padx=12, pady=(0,8))

        model_controls = ctk.CTkFrame(right, fg_color=CINZA_CARD, corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        self._model_controls = model_controls
        model_row = ctk.CTkFrame(model_controls, fg_color="transparent"); model_row.pack(fill="x", padx=8, pady=8)
        self._model_var = tk.StringVar(value="Nenhum modelo")
        self._model_menu = ctk.CTkOptionMenu(model_row, variable=self._model_var, values=db_model_names() or ["Nenhum modelo"], height=32, font=ctk.CTkFont(family="Segoe UI", size=11))
        self._model_menu.pack(side="left", fill="x", expand=True, padx=(0,5))
        ctk.CTkButton(model_row, text="Salvar atual", width=95, height=32, font=ctk.CTkFont(family="Segoe UI", size=10), command=self._salvar_modelo).pack(side="left", padx=2)
        ctk.CTkButton(model_row, text="Carregar", width=82, height=32, font=ctk.CTkFont(family="Segoe UI", size=10), fg_color=AZUL_MED, command=self._carregar_modelo).pack(side="left", padx=(2,0))

        self._ped_frame = ctk.CTkScrollableFrame(right, fg_color=CINZA_CARD,
            corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        self._ped_frame.pack(fill="both", expand=True, pady=(0,6))

        actions = ctk.CTkFrame(right, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        actions.pack(fill="x", pady=(0,2))
        ctk.CTkButton(actions, text="Gerar planilha para cotação", font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"), height=48, fg_color=VERDE, hover_color="#0F6E56", corner_radius=9, command=self._gerar_pedido).pack(fill="x", padx=10, pady=(10,6))
        ctk.CTkButton(actions, text="Compartilhar pelo WhatsApp", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), height=38, fg_color=AZUL_MED, hover_color=AZUL_ESCURO, corner_radius=9, command=self._whatsapp_pedido).pack(fill="x", padx=10, pady=(0,10))

        # Carga inicial
        self._reload_cache()
        draft = db_load_draft()
        for p in db_produtos():
            if p["id"] in draft:
                qtd = tk.StringVar(value=draft[p["id"]]); qtd.trace_add("write", lambda *_: self._save_draft())
                self._ped_sel[p["id"]] = {"prod": p, "qtd": qtd}
        self._render_ped_atual()

    def _reload_cache(self, busca=""):
        """Recarrega cache do DB e popula a Treeview — O(n) widgets zero."""
        categoria = self._cat_filter_var.get() if hasattr(self, "_cat_filter_var") else "Todas as categorias"
        self._todos_prods = db_produtos(busca, categoria)
        self._tree_populate(self._todos_prods)

    def _category_filter_changed(self, value=None):
        self._reload_cache(self._busca_var.get().strip())

    def _refresh_categories(self):
        if not hasattr(self, "_cat_filter"): return
        values = ["Todas as categorias"] + db_categorias()
        current = self._cat_filter_var.get()
        self._cat_filter.configure(values=values)
        if current not in values: self._cat_filter_var.set("Todas as categorias")
        self._reload_cache(self._busca_var.get().strip())
        self._refresh_history_selectors()

    def _refresh_models(self):
        if not hasattr(self, "_model_menu"): return
        values = db_model_names() or ["Nenhum modelo"]
        self._model_menu.configure(values=values)
        if self._model_var.get() not in values: self._model_var.set(values[0])

    def _toggle_model_controls(self):
        if self._model_controls.winfo_manager():
            self._model_controls.pack_forget()
            self._models_toggle.configure(text="Modelos ▾")
        else:
            self._model_controls.pack(fill="x", pady=(0,6), before=self._ped_frame)
            self._models_toggle.configure(text="Modelos ▴")

    def _salvar_modelo(self):
        if not self._ped_sel:
            messagebox.showinfo("Pedido vazio", "Adicione produtos ao pedido antes de salvar um modelo."); return
        name = ctk.CTkInputDialog(text="Nome para esta lista frequente", title="Salvar modelo de pedido").get_input()
        if not name or not name.strip(): return
        name = name.strip()
        if name in db_model_names() and not messagebox.askyesno("Substituir modelo", f"O modelo '{name}' já existe. Deseja atualizá-lo?"): return
        db_save_model(name, {pid:item["qtd"].get() for pid,item in self._ped_sel.items()})
        self._refresh_models(); self._model_var.set(name)
        messagebox.showinfo("Modelo salvo", f"'{name}' está disponível para os próximos pedidos.")

    def _carregar_modelo(self):
        name = self._model_var.get()
        if not name or name == "Nenhum modelo": return
        dados = db_load_model(name)
        products = {p["id"]:p for p in db_produtos()}
        missing = 0; self._ped_sel.clear()
        for raw_id, quantity in dados.items():
            pid = int(raw_id)
            if pid not in products: missing += 1; continue
            qtd = tk.StringVar(value=str(quantity)); qtd.trace_add("write", lambda *_: self._save_draft())
            self._ped_sel[pid] = {"prod":products[pid],"qtd":qtd}
        self._save_draft(); self._tree_populate(self._todos_prods); self._render_ped_atual(); self._update_quote_status()
        msg = f"Modelo '{name}' carregado."
        if missing: msg += f" {missing} produto(s) não existem mais no catálogo e foram ignorados."
        messagebox.showinfo("Pedido carregado", msg)

    def _busca_changed(self, *_):
        """Aguarda uma pausa curta na digitação antes de filtrar o catálogo."""
        if self._busca_job:
            self.after_cancel(self._busca_job)
        self._busca_job = self.after(200, self._do_busca)

    def _do_busca(self):
        self._busca_job = None
        busca = self._busca_var.get().strip()
        self._reload_cache(busca)

    def _tree_populate(self, produtos):
        """Limpa e repopula a Treeview com a lista — operação nativa, muito rápida."""
        self._tree.delete(*self._tree.get_children())
        ids_sel = set(self._ped_sel.keys())
        for p in produtos:
            tag = ("sel_ped",) if p["id"] in ids_sel else ()
            venda_str = f"R$ {p['venda']:.2f}" if p.get("venda") else "—"
            self._tree.insert("", "end", iid=str(p["id"]),
                              values=(p["nome"], p.get("categoria", ""), venda_str),
                              tags=tag)

    def _selected_prod(self):
        sel = self._tree.selection()
        if not sel:
            return None
        pid = int(sel[0])
        return next((p for p in self._todos_prods if p["id"] == pid), None)

    def _selection_changed(self, event=None):
        if hasattr(self, "_add_selected_btn"):
            self._add_selected_btn.configure(state="normal" if self._tree.selection() else "disabled")

    def _tree_double_click(self, event=None):
        prod = self._selected_prod()
        if prod:
            self._add_ao_pedido(prod)

    def _tree_delete_key(self, event=None):
        self._ctx_del_banco()
        return "break"

    def _tree_right_click(self, event):
        row = self._tree.identify_row(event.y)
        if row:
            self._tree.selection_set(row)
            self._ctx_menu.post(event.x_root, event.y_root)

    def _ctx_add_pedido(self):
        prod = self._selected_prod()
        if prod:
            self._add_ao_pedido(prod)

    def _ctx_del_banco(self):
        prod = self._selected_prod()
        if prod and messagebox.askyesno("Confirmar", f"Remover '{prod['nome']}' do banco?"):
            self._remover_do_banco(prod["id"])

    def _add_ao_pedido(self, prod):
        pid = prod["id"]
        if pid not in self._ped_sel:
            qtd = tk.StringVar(value=prod.get("quant") or "1"); qtd.trace_add("write", lambda *_: self._save_draft())
            self._ped_sel[pid] = {"prod": prod, "qtd": qtd}
        self._save_draft()
        self._tree_populate(self._todos_prods)
        self._render_ped_atual()
        self._update_quote_status()

    def _remover_do_pedido(self, pid):
        self._ped_sel.pop(pid, None)
        self._save_draft()
        self._tree_populate(self._todos_prods)
        self._render_ped_atual()
        self._update_quote_status()

    def _remover_do_banco(self, pid):
        db_remove_produto(pid)
        self._ped_sel.pop(pid, None)
        self._save_draft()
        self._refresh_categories()
        self._render_ped_atual()
        self._atualizar_catalogo_completo()
        self._update_quote_status()

    def _limpar_pedido(self):
        self._ped_sel.clear()
        self._save_draft()
        self._tree_populate(self._todos_prods)
        self._render_ped_atual()
        self._update_quote_status()

    def _save_draft(self):
        try: db_save_draft({pid: item["qtd"].get() for pid,item in self._ped_sel.items()})
        except Exception: pass

    def _adjust_quantity(self, var, delta):
        raw = var.get().strip()
        match = re.match(r"^(\d+)(.*)$", raw)
        number, suffix = (int(match.group(1)), match.group(2)) if match else (1, "")
        var.set(str(max(1, number + delta)) + suffix)

    def _render_ped_atual(self):
        for w in self._ped_frame.winfo_children():
            w.destroy()
        if not self._ped_sel:
            ctk.CTkLabel(self._ped_frame,
                text="Nenhum produto.\nDê duplo clique na lista.",
                font=ctk.CTkFont(family="Segoe UI", size=12),
                text_color=TEXTO_CLARO, justify="center").pack(pady=24)
            return
        for pid, item in self._ped_sel.items():
            prod    = item["prod"]
            qtd_var = item["qtd"]
            card = ctk.CTkFrame(self._ped_frame, fg_color=CINZA_BG,
                corner_radius=7, border_width=1, border_color=CINZA_BORDA)
            card.pack(fill="x", pady=2, padx=4)
            row = ctk.CTkFrame(card, fg_color="transparent")
            row.pack(fill="x", padx=8, pady=5)
            # nome
            ctk.CTkLabel(row, text=prod["nome"],
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=TEXTO_ESCURO, anchor="w", wraplength=150).pack(anchor="w")
            # controles
            ctrl = ctk.CTkFrame(row, fg_color="transparent")
            ctrl.pack(anchor="w", pady=(2,0))
            ctk.CTkButton(ctrl, text="−", width=22, height=22,
                fg_color=CINZA_CARD, hover_color=CINZA_BORDA,
                text_color=TEXTO_ESCURO, corner_radius=4,
                font=ctk.CTkFont(size=13),
                command=lambda v=qtd_var: self._adjust_quantity(v, -1)
            ).pack(side="left")
            ctk.CTkEntry(ctrl, textvariable=qtd_var, width=38, height=22,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                justify="center").pack(side="left", padx=3)
            ctk.CTkButton(ctrl, text="+", width=22, height=22,
                fg_color=CINZA_CARD, hover_color=CINZA_BORDA,
                text_color=TEXTO_ESCURO, corner_radius=4,
                font=ctk.CTkFont(size=13),
                command=lambda v=qtd_var: self._adjust_quantity(v, 1)
            ).pack(side="left")
            ctk.CTkLabel(ctrl, text=prod.get("categoria", ""),
                font=ctk.CTkFont(family="Segoe UI", size=10),
                text_color=TEXTO_CLARO).pack(side="left", padx=(4,0))
            ctk.CTkButton(row, text="✕", width=20, height=20,
                fg_color="transparent", hover_color="#FDECEA",
                text_color="#C0392B", corner_radius=4,
                font=ctk.CTkFont(size=11),
                command=lambda p=pid: self._remover_do_pedido(p)
            ).pack(side="right", anchor="n")

    def _dialog_add_produto(self, produto=None):
        produto = produto or {}
        dlg = ctk.CTkToplevel(self)
        dlg.title("Editar produto" if produto else "Adicionar produto")
        dlg.geometry("480x520")
        dlg.minsize(460, 500)
        dlg.resizable(True, True)
        dlg.transient(self)
        dlg.grab_set()
        f = ctk.CTkFrame(dlg, fg_color=CINZA_BG)
        f.pack(fill="both", expand=True, padx=16, pady=16)
        actions = ctk.CTkFrame(f, fg_color="transparent")
        actions.pack(side="bottom", fill="x", pady=(16, 0))
        ctk.CTkLabel(f, text="Nome do produto",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXTO_MEDIO).pack(anchor="w")
        e_nome = ctk.CTkEntry(f, font=ctk.CTkFont(family="Segoe UI", size=12), height=32)
        e_nome.pack(fill="x", pady=(2,10))
        e_nome.insert(0, produto.get("nome", ""))
        e_nome.focus()
        ctk.CTkLabel(f, text="Venda (R$)").pack(anchor="w")
        e_venda = ctk.CTkEntry(f, font=ctk.CTkFont(family="Segoe UI", size=12), height=32)
        e_venda.pack(fill="x", pady=(2,0))
        if produto.get("venda") is not None: e_venda.insert(0, str(produto["venda"]))
        ctk.CTkLabel(f, text="Categoria").pack(anchor="w")
        e_cat = ctk.CTkEntry(f, height=30); e_cat.pack(fill="x", pady=(2,0)); e_cat.insert(0, produto.get("categoria", ""))
        ctk.CTkLabel(f, text="Quant. (ex. 5 CX)").pack(anchor="w")
        e_quant = ctk.CTkEntry(f, height=30); e_quant.pack(fill="x", pady=(2,0)); e_quant.insert(0, produto.get("quant", "1"))
        def salvar():
            nome = e_nome.get().strip()
            if not nome:
                messagebox.showwarning("Campo obrigatório", "Digite o nome do produto.", parent=dlg); return
            try:
                venda = limpar_preco(e_venda.get()) if e_venda.get().strip() else None
                if venda is not None and (pd.isna(venda) or float(venda) < 0):
                    raise ValueError("O preço de venda precisa ser um número igual ou maior que zero.")
                db_save_produto(nome, venda, e_cat.get(), produto.get("id"), e_quant.get())
                dlg.destroy(); self._refresh_categories()
                self._atualizar_catalogo_completo()
                messagebox.showinfo("Produto salvo", f"{nome.strip().upper()} foi salvo com sucesso.", parent=self)
            except ValueError as exc:
                messagebox.showerror("Preço inválido", str(exc) or "Digite um valor como 2,50.", parent=dlg)
            except sqlite3.IntegrityError:
                messagebox.showerror("Produto duplicado", "Já existe um produto com esse nome.", parent=dlg)
        ctk.CTkButton(actions, text="Cancelar", height=40, fg_color="#E8EEF5", hover_color="#D8E2EE", text_color=TEXTO_ESCURO,
            command=dlg.destroy).pack(side="left", expand=True, fill="x", padx=(0,6))
        ctk.CTkButton(actions, text="Salvar produto", height=40,
            fg_color=AZUL_ESCURO, hover_color=AZUL_MED, corner_radius=8,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=salvar).pack(side="left", expand=True, fill="x", padx=(6,0))
        e_nome.bind("<Return>", lambda e: salvar())
        dlg.bind("<Escape>", lambda _event: dlg.destroy())

    def _importar_excel(self):
        path = filedialog.askopenfilename(
            title="Selecionar planilha de produtos",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if not path: return
        try:
            n = db_importar_excel(path)
            messagebox.showinfo("Importação concluída", f"{n} produto(s) importado(s) com sucesso!")
            self._refresh_categories()
            self._atualizar_catalogo_completo()
        except Exception as e:
            messagebox.showerror("Erro na importação", str(e))

    def _gerar_pedido(self):
        if not self._ped_sel:
            messagebox.showwarning("Atenção", "Selecione ao menos um produto.")
            return
        pasta = filedialog.askdirectory(title="Escolha a pasta para salvar os pedidos")
        if not pasta: return
        produtos_com_qtd = []
        for pid, item in self._ped_sel.items():
            prod = item["prod"]
            produtos_com_qtd.append({"nome": prod["nome"], "quantidade": item["qtd"].get(), "venda": prod.get("venda")})
        self._planilha_quote_items = [item["nome"] for item in produtos_com_qtd]
        if hasattr(self, "_planilha_canvas") and self._planilha_mode_var.get() == "Cotação para fornecedor":
            self._atualizar_visualizacao_planilha()
        caminho = gerar_excel_pedido(produtos_com_qtd, "", pasta, apenas_produto_preco=True)
        self._save_draft()
        self._ultimo_pedido_path = str(caminho)
        self._ultimo_pedido_selecao = {pid: item["qtd"].get() for pid,item in self._ped_sel.items()}
        self._abrir_dialog_envio(str(caminho))

    def _whatsapp_pedido(self):
        path = getattr(self, "_ultimo_pedido_path", None)
        if not path or not Path(path).exists():
            messagebox.showinfo("Gere a planilha primeiro", "Clique em 'Gerar planilha para cotação'. Depois você poderá escolher os fornecedores para compartilhar.")
            return
        atual = {pid: item["qtd"].get() for pid,item in self._ped_sel.items()}
        if atual != getattr(self, "_ultimo_pedido_selecao", {}):
            messagebox.showinfo("Planilha desatualizada", "O pedido foi alterado desde que a planilha foi criada. Gere uma nova planilha antes de compartilhar.")
            return
        self._abrir_dialog_envio(path)

    def _abrir_dialog_envio(self, path):
        fornecedores = db_fornecedores()
        if not fornecedores:
            messagebox.showinfo("Cadastre fornecedores", f"Planilha criada:\n{path}\n\nCadastre os fornecedores e seus telefones na aba Fornecedores para preparar o envio pelo WhatsApp.")
            return
        dlg = ctk.CTkToplevel(self); dlg.title("Compartilhar planilha de cotação"); dlg.geometry("800x760"); dlg.minsize(680,640); dlg.transient(self); dlg.grab_set()
        frame = ctk.CTkFrame(dlg, fg_color=CINZA_BG); frame.pack(fill="both", expand=True, padx=18, pady=16)
        actions = ctk.CTkFrame(frame, fg_color="transparent")
        actions.pack(side="bottom", fill="x", pady=(8,0))
        ctk.CTkLabel(frame, text="Planilha pronta para compartilhar", font=ctk.CTkFont(family="Segoe UI", size=19, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w")
        ctk.CTkLabel(frame, text="Marque um ou mais fornecedores. O WhatsApp abrirá uma conversa separada com a mesma mensagem para cada um.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO, wraplength=700, justify="left").pack(anchor="w", pady=(3,10))
        filecard = ctk.CTkFrame(frame, fg_color=CINZA_CARD, corner_radius=9, border_width=1, border_color=CINZA_BORDA); filecard.pack(fill="x", pady=(0,10))
        ctk.CTkLabel(filecard, text="ARQUIVO QUE SERÁ ANEXADO", font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"), text_color=TEXTO_CLARO).pack(anchor="w", padx=12, pady=(8,2))
        ctk.CTkLabel(filecard, text=Path(path).name, font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=12)
        ctk.CTkLabel(filecard, text=path, font=ctk.CTkFont(family="Segoe UI", size=9), text_color=TEXTO_MEDIO, wraplength=680, justify="left").pack(anchor="w", padx=12, pady=(1,8))
        checks = []
        select_all = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(frame, text="Selecionar todos os fornecedores com telefone", variable=select_all,
            command=lambda: [var.set(select_all.get()) for _,_,var in checks]).pack(anchor="w", pady=(0,4))
        listbox = ctk.CTkScrollableFrame(frame, fg_color=CINZA_CARD, corner_radius=9, border_width=1, border_color=CINZA_BORDA, height=150); listbox.pack(fill="x", pady=(0,10))
        for supplier in fornecedores:
            phone = re.sub(r"\D", "", supplier.get("telefone", ""))
            var = tk.BooleanVar(value=False)
            line = ctk.CTkFrame(listbox, fg_color="transparent"); line.pack(fill="x", padx=8, pady=3)
            check = ctk.CTkCheckBox(line, text=supplier["nome"], variable=var, state="normal" if phone else "disabled")
            check.pack(side="left", padx=4)
            ctk.CTkLabel(line, text=("+" + phone if phone else "Telefone não cadastrado — veja a aba Fornecedores"), font=ctk.CTkFont(family="Segoe UI", size=10), text_color=TEXTO_MEDIO if phone else "#A32D2D").pack(side="right", padx=4)
            checks.append((supplier, phone, var))

        ctk.CTkLabel(frame, text="MENSAGEM (você pode editar antes de abrir o WhatsApp)", font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"), text_color=TEXTO_CLARO).pack(anchor="w", pady=(0,4))
        message = ctk.CTkTextbox(frame, height=170, font=ctk.CTkFont(family="Segoe UI", size=11), fg_color=CINZA_CARD, text_color=TEXTO_ESCURO, corner_radius=8, border_width=1, border_color=CINZA_BORDA)
        message.pack(fill="both", expand=True)
        message.insert("1.0", "Olá, {fornecedor}! Segue a planilha para cotação.\n\nPara facilitar a importação, por favor:\n• Preencha somente a coluna 'Preço Unitário (R$)'.\n• Digite o preço como número, por exemplo 12,50.\n• Se não tiver o produto, deixe o preço em branco.\n• Não altere nomes dos produtos, quantidades nem os cabeçalhos.\n• Salve e devolva esta mesma planilha em formato Excel (.xlsx).\n\nObrigado!")
        note = ctk.CTkLabel(frame, text="O WhatsApp não anexa arquivos por link. Depois que a conversa abrir, anexe manualmente o arquivo mostrado acima e revise antes de enviar.", font=ctk.CTkFont(family="Segoe UI", size=10), text_color=TEXTO_MEDIO, wraplength=700, justify="left")
        note.pack(anchor="w", pady=(7,3))
        def open_folder():
            if sys.platform == "win32": os.startfile(str(Path(path).parent))
            else: os.system(f'xdg-open "{Path(path).parent}"')
        ctk.CTkButton(actions, text="Abrir pasta da planilha", fg_color="#5A7A9A", hover_color=AZUL_ESCURO, command=open_folder).pack(side="left")
        def abrir_conversas():
            selected = [(s,p) for s,p,v in checks if v.get() and p]
            if not selected:
                messagebox.showwarning("Selecione fornecedores", "Marque pelo menos um fornecedor com telefone cadastrado.", parent=dlg); return
            template = message.get("1.0", "end").strip()
            import webbrowser
            for supplier, phone in selected:
                body = template.replace("{fornecedor}", supplier["nome"])
                webbrowser.open("https://wa.me/" + phone + "?text=" + urllib.parse.quote(body), new=2)
            messagebox.showinfo("Conversas abertas", "As conversas foram abertas com a mensagem pronta. Anexe a mesma planilha em cada conversa e pressione Enviar.", parent=dlg)
            dlg.destroy()
        ctk.CTkButton(actions, text="Abrir WhatsApp para selecionados", height=38, fg_color=VERDE, hover_color="#0F6E56", command=abrir_conversas).pack(side="right")
