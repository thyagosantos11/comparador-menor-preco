import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

from constants import (
    AZUL_ESCURO, AZUL_MED, CINZA_BG, CINZA_CARD, CINZA_BORDA,
    TEXTO_CLARO, TEXTO_ESCURO, TEXTO_MEDIO, VERDE,
)
from core.exportador import gerar_excel_pedido
from database.db import (
    adicionar_fornecedor, adicionar_produto,
    importar_do_excel, listar_fornecedores, listar_produtos,
    remover_fornecedor, remover_produto,
)


class AbaPedido(ctk.CTkFrame):
    def __init__(self, parent):
        super().__init__(parent, fg_color=CINZA_BG)
        self.pack(fill="both", expand=True)

        self._ped_sel: dict   = {}   # id -> {"prod": dict, "qtd": StringVar}
        self._busca_job       = None
        self._todos_prods: list = []

        self._build_layout()
        self._reload_cache()
        self._render_forn_tags()

    # ── Layout ────────────────────────────────────────────────────────────────

    def _build_layout(self) -> None:
        paned = tk.PanedWindow(
            self, orient=tk.HORIZONTAL, bg=CINZA_BG, sashwidth=6, sashrelief="flat"
        )
        paned.pack(fill="both", expand=True)

        left  = ctk.CTkFrame(paned, fg_color=CINZA_BG)
        right = ctk.CTkFrame(paned, fg_color=CINZA_BG)
        paned.add(left,  minsize=380)
        paned.add(right, minsize=260)

        self._build_painel_banco(left)
        self._build_painel_pedido(right)

    def _build_painel_banco(self, parent) -> None:
        # Toolbar
        tb = ctk.CTkFrame(parent, fg_color=CINZA_CARD, corner_radius=10,
                          border_width=1, border_color=CINZA_BORDA)
        tb.pack(fill="x", pady=(0, 6))
        tbi = ctk.CTkFrame(tb, fg_color="transparent")
        tbi.pack(fill="x", padx=12, pady=8)

        ctk.CTkLabel(tbi, text="🗄  Banco de Produtos",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=TEXTO_ESCURO).pack(side="left")
        ctk.CTkButton(tbi, text="📥 Importar Excel", width=128, height=28,
            fg_color=AZUL_ESCURO, hover_color=AZUL_MED, corner_radius=7,
            font=ctk.CTkFont(family="Segoe UI", size=11),
            command=self._importar_excel).pack(side="right", padx=(4, 0))
        ctk.CTkButton(tbi, text="+ Produto", width=84, height=28,
            fg_color="#5A7A9A", hover_color="#4A6A8A", corner_radius=7,
            font=ctk.CTkFont(family="Segoe UI", size=11),
            command=self._dialog_add_produto).pack(side="right", padx=(4, 0))

        # Campo de busca com debounce
        busca_frame = ctk.CTkFrame(parent, fg_color=CINZA_CARD, corner_radius=10,
                                   border_width=1, border_color=CINZA_BORDA)
        busca_frame.pack(fill="x", pady=(0, 6))
        self._busca_var = tk.StringVar()
        self._busca_var.trace_add("write", self._busca_changed)
        ctk.CTkEntry(busca_frame, textvariable=self._busca_var,
            placeholder_text="🔍  Buscar produto...",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            border_width=0, fg_color="transparent", height=34
        ).pack(fill="x", padx=10, pady=3)

        # Treeview virtualizado
        tree_frame = ctk.CTkFrame(parent, fg_color=CINZA_CARD, corner_radius=10,
                                  border_width=1, border_color=CINZA_BORDA)
        tree_frame.pack(fill="both", expand=True, pady=(0, 0))

        style = ttk.Style()
        style.theme_use("default")
        style.configure("Pedido.Treeview",
            background=CINZA_CARD, fieldbackground=CINZA_CARD,
            foreground=TEXTO_ESCURO, rowheight=28,
            font=("Segoe UI", 11), borderwidth=0)
        style.configure("Pedido.Treeview.Heading",
            background=AZUL_ESCURO, foreground="white",
            font=("Segoe UI", 10, "bold"), relief="flat")
        style.map("Pedido.Treeview",
            background=[("selected", "#D0E4F7")],
            foreground=[("selected", TEXTO_ESCURO)])

        self._tree = ttk.Treeview(
            tree_frame, columns=("nome", "unidade", "venda"),
            show="headings", style="Pedido.Treeview", selectmode="browse"
        )
        self._tree.heading("nome",    text="Produto")
        self._tree.heading("unidade", text="Unidade")
        self._tree.heading("venda",   text="Venda R$")
        self._tree.column("nome",    width=300, stretch=True)
        self._tree.column("unidade", width=80,  stretch=False, anchor="center")
        self._tree.column("venda",   width=80,  stretch=False, anchor="center")
        self._tree.tag_configure("sel_ped", background="#D6EAF8", foreground=AZUL_ESCURO)

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        self._tree.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
        vsb.pack(side="right", fill="y", pady=6, padx=(0, 4))

        self._tree.bind("<Double-1>", self._tree_double_click)
        self._tree.bind("<Return>",   self._tree_double_click)
        self._tree.bind("<Delete>",   self._tree_delete_key)
        self._tree.bind("<Button-3>", self._tree_right_click)

        self._ctx_menu = tk.Menu(self, tearoff=0)
        self._ctx_menu.add_command(label="➕  Adicionar ao pedido", command=self._ctx_add_pedido)
        self._ctx_menu.add_command(label="🗑  Remover do banco",    command=self._ctx_del_banco)

        ctk.CTkLabel(parent,
            text="Duplo clique ou Enter → adicionar  •  Del → remover do banco  •  Botão direito → opções",
            font=ctk.CTkFont(family="Segoe UI", size=10),
            text_color=TEXTO_CLARO).pack(anchor="w", padx=4, pady=(4, 0))

    def _build_painel_pedido(self, parent) -> None:
        # Cabeçalho
        ped_hdr = ctk.CTkFrame(parent, fg_color=CINZA_CARD, corner_radius=10,
                               border_width=1, border_color=CINZA_BORDA)
        ped_hdr.pack(fill="x", pady=(0, 6))
        phi = ctk.CTkFrame(ped_hdr, fg_color="transparent")
        phi.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(phi, text="📋  Pedido atual",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=TEXTO_ESCURO).pack(side="left")
        ctk.CTkButton(phi, text="✕ Limpar", width=68, height=26,
            fg_color="transparent", hover_color="#FDECEA",
            text_color="#C0392B", corner_radius=6,
            font=ctk.CTkFont(family="Segoe UI", size=11),
            command=self._limpar_pedido).pack(side="right")

        self._ped_frame = ctk.CTkScrollableFrame(
            parent, fg_color=CINZA_CARD, corner_radius=10,
            border_width=1, border_color=CINZA_BORDA
        )
        self._ped_frame.pack(fill="both", expand=True, pady=(0, 6))

        # Fornecedores
        fcard = ctk.CTkFrame(parent, fg_color=CINZA_CARD, corner_radius=10,
                             border_width=1, border_color=CINZA_BORDA)
        fcard.pack(fill="x", pady=(0, 6))
        fi = ctk.CTkFrame(fcard, fg_color="transparent")
        fi.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(fi, text="FORNECEDORES",
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
            text_color=TEXTO_CLARO).pack(anchor="w", pady=(0, 5))
        self._forn_tags_frame = ctk.CTkFrame(fi, fg_color="transparent")
        self._forn_tags_frame.pack(fill="x", pady=(0, 5))
        frow = ctk.CTkFrame(fi, fg_color="transparent")
        frow.pack(fill="x")
        self._entry_forn = ctk.CTkEntry(frow, placeholder_text="Nome do fornecedor",
            font=ctk.CTkFont(family="Segoe UI", size=12), height=30)
        self._entry_forn.pack(side="left", fill="x", expand=True)
        self._entry_forn.bind("<Return>", lambda e: self._adicionar_fornecedor())
        ctk.CTkButton(frow, text="+", width=30, height=30,
            fg_color=AZUL_ESCURO, hover_color=AZUL_MED, corner_radius=6,
            font=ctk.CTkFont(size=14),
            command=self._adicionar_fornecedor).pack(side="left", padx=(4, 0))

        ctk.CTkButton(parent, text="📥  Gerar planilhas de pedido",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            height=44, fg_color=VERDE, hover_color="#0F6E56", corner_radius=10,
            command=self._gerar_pedido).pack(fill="x")

    # ── Cache e busca ──────────────────────────────────────────────────────────

    def _reload_cache(self, busca: str = "") -> None:
        self._todos_prods = listar_produtos(busca)
        self._tree_populate(self._todos_prods)

    def _busca_changed(self, *_) -> None:
        if self._busca_job:
            self.after_cancel(self._busca_job)
        self._busca_job = self.after(200, self._do_busca)

    def _do_busca(self) -> None:
        self._busca_job = None
        self._reload_cache(self._busca_var.get().strip())

    def _tree_populate(self, produtos: list) -> None:
        self._tree.delete(*self._tree.get_children())
        ids_sel = set(self._ped_sel.keys())
        for p in produtos:
            tag       = ("sel_ped",) if p["id"] in ids_sel else ()
            venda_str = f"R$ {p['venda']:.2f}" if p.get("venda") else "—"
            self._tree.insert("", "end", iid=str(p["id"]),
                              values=(p["nome"], p["unidade"], venda_str), tags=tag)

    # ── Interação com a Treeview ───────────────────────────────────────────────

    def _selected_prod(self) -> dict | None:
        sel = self._tree.selection()
        if not sel:
            return None
        pid = int(sel[0])
        return next((p for p in self._todos_prods if p["id"] == pid), None)

    def _tree_double_click(self, _=None) -> None:
        prod = self._selected_prod()
        if prod:
            self._add_ao_pedido(prod)

    def _tree_delete_key(self, _=None) -> None:
        prod = self._selected_prod()
        if prod:
            self._remover_do_banco(prod["id"])

    def _tree_right_click(self, event) -> None:
        row = self._tree.identify_row(event.y)
        if row:
            self._tree.selection_set(row)
            self._ctx_menu.post(event.x_root, event.y_root)

    def _ctx_add_pedido(self) -> None:
        prod = self._selected_prod()
        if prod:
            self._add_ao_pedido(prod)

    def _ctx_del_banco(self) -> None:
        prod = self._selected_prod()
        if prod and messagebox.askyesno("Confirmar", f"Remover '{prod['nome']}' do banco?"):
            self._remover_do_banco(prod["id"])

    # ── Pedido ─────────────────────────────────────────────────────────────────

    def _add_ao_pedido(self, prod: dict) -> None:
        pid = prod["id"]
        if pid not in self._ped_sel:
            self._ped_sel[pid] = {"prod": prod, "qtd": tk.StringVar(value="1")}
        self._tree_populate(self._todos_prods)
        self._render_ped_atual()

    def _remover_do_pedido(self, pid: int) -> None:
        self._ped_sel.pop(pid, None)
        self._tree_populate(self._todos_prods)
        self._render_ped_atual()

    def _remover_do_banco(self, pid: int) -> None:
        remover_produto(pid)
        self._ped_sel.pop(pid, None)
        self._reload_cache(self._busca_var.get().strip())
        self._render_ped_atual()

    def _limpar_pedido(self) -> None:
        self._ped_sel.clear()
        self._tree_populate(self._todos_prods)
        self._render_ped_atual()

    def _render_ped_atual(self) -> None:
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
            ctk.CTkLabel(row, text=prod["nome"],
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=TEXTO_ESCURO, anchor="w", wraplength=150).pack(anchor="w")
            ctrl = ctk.CTkFrame(row, fg_color="transparent")
            ctrl.pack(anchor="w", pady=(2, 0))
            ctk.CTkButton(ctrl, text="−", width=22, height=22,
                fg_color=CINZA_CARD, hover_color=CINZA_BORDA,
                text_color=TEXTO_ESCURO, corner_radius=4,
                font=ctk.CTkFont(size=13),
                command=lambda v=qtd_var: v.set(str(max(1, int(v.get() or 1) - 1)))
            ).pack(side="left")
            ctk.CTkEntry(ctrl, textvariable=qtd_var, width=38, height=22,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                justify="center").pack(side="left", padx=3)
            ctk.CTkButton(ctrl, text="+", width=22, height=22,
                fg_color=CINZA_CARD, hover_color=CINZA_BORDA,
                text_color=TEXTO_ESCURO, corner_radius=4,
                font=ctk.CTkFont(size=13),
                command=lambda v=qtd_var: v.set(str(int(v.get() or 1) + 1))
            ).pack(side="left")
            ctk.CTkLabel(ctrl, text=prod["unidade"],
                font=ctk.CTkFont(family="Segoe UI", size=10),
                text_color=TEXTO_CLARO).pack(side="left", padx=(4, 0))
            ctk.CTkButton(row, text="✕", width=20, height=20,
                fg_color="transparent", hover_color="#FDECEA",
                text_color="#C0392B", corner_radius=4,
                font=ctk.CTkFont(size=11),
                command=lambda p=pid: self._remover_do_pedido(p)
            ).pack(side="right", anchor="n")

    # ── Fornecedores ───────────────────────────────────────────────────────────

    def _render_forn_tags(self) -> None:
        for w in self._forn_tags_frame.winfo_children():
            w.destroy()
        for forn in listar_fornecedores():
            tag = ctk.CTkFrame(self._forn_tags_frame, fg_color="#EEF3FB", corner_radius=14)
            tag.pack(side="left", padx=(0, 4), pady=2)
            ctk.CTkLabel(tag, text=forn["nome"],
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=AZUL_ESCURO).pack(side="left", padx=(8, 2), pady=3)
            ctk.CTkButton(tag, text="✕", width=16, height=16,
                fg_color="transparent", hover_color="#D0DAE8",
                text_color=TEXTO_CLARO, corner_radius=8,
                font=ctk.CTkFont(size=9),
                command=lambda f=forn: self._remover_fornecedor(f["id"])
            ).pack(side="left", padx=(0, 4))

    def _adicionar_fornecedor(self) -> None:
        nome = self._entry_forn.get().strip()
        if not nome:
            return
        adicionar_fornecedor(nome)
        self._entry_forn.delete(0, "end")
        self._render_forn_tags()

    def _remover_fornecedor(self, fid: int) -> None:
        remover_fornecedor(fid)
        self._render_forn_tags()

    # ── Dialogs ────────────────────────────────────────────────────────────────

    def _dialog_add_produto(self) -> None:
        dlg = ctk.CTkToplevel(self)
        dlg.title("Adicionar produto")
        dlg.geometry("380x200")
        dlg.grab_set()

        f = ctk.CTkFrame(dlg, fg_color=CINZA_BG)
        f.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(f, text="Nome do produto",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXTO_MEDIO).pack(anchor="w")
        e_nome = ctk.CTkEntry(f, font=ctk.CTkFont(family="Segoe UI", size=12), height=32)
        e_nome.pack(fill="x", pady=(2, 10))
        e_nome.focus()

        r2 = ctk.CTkFrame(f, fg_color="transparent")
        r2.pack(fill="x")
        c1 = ctk.CTkFrame(r2, fg_color="transparent")
        c1.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ctk.CTkLabel(c1, text="Unidade",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXTO_MEDIO).pack(anchor="w")
        e_unid = ctk.CTkEntry(c1, font=ctk.CTkFont(family="Segoe UI", size=12), height=32)
        e_unid.pack(fill="x", pady=(2, 0))

        c2 = ctk.CTkFrame(r2, fg_color="transparent")
        c2.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(c2, text="Venda (R$)",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXTO_MEDIO).pack(anchor="w")
        e_venda = ctk.CTkEntry(c2, font=ctk.CTkFont(family="Segoe UI", size=12), height=32)
        e_venda.pack(fill="x", pady=(2, 0))

        def salvar():
            nome = e_nome.get().strip()
            if not nome:
                return
            unidade = e_unid.get().strip() or "un"
            try:
                venda = float(e_venda.get().replace(",", "."))
            except Exception:
                venda = None
            adicionar_produto(nome, unidade, venda)
            dlg.destroy()
            self._reload_cache(self._busca_var.get().strip())

        ctk.CTkButton(f, text="Salvar", height=34,
            fg_color=AZUL_ESCURO, hover_color=AZUL_MED, corner_radius=8,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=salvar).pack(fill="x", pady=(12, 0))
        e_nome.bind("<Return>", lambda e: salvar())

    def _importar_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecionar planilha de produtos",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if not path:
            return
        try:
            n = importar_do_excel(path)
            messagebox.showinfo("Importação concluída", f"{n} produto(s) importado(s) com sucesso!")
            self._reload_cache(self._busca_var.get().strip())
        except Exception as e:
            messagebox.showerror("Erro na importação", str(e))

    def _gerar_pedido(self) -> None:
        if not self._ped_sel:
            messagebox.showwarning("Atenção", "Selecione ao menos um produto.")
            return
        fornecedores = listar_fornecedores()
        if not fornecedores:
            messagebox.showwarning("Atenção", "Cadastre ao menos um fornecedor.")
            return
        pasta = filedialog.askdirectory(title="Escolha a pasta para salvar os pedidos")
        if not pasta:
            return

        produtos_com_qtd = []
        for pid, item in self._ped_sel.items():
            prod = item["prod"]
            try:
                qtd = int(item["qtd"].get())
            except Exception:
                qtd = 1
            produtos_com_qtd.append({
                "nome": prod["nome"],
                "unidade": prod["unidade"],
                "quantidade": qtd,
            })

        gerados = []
        for forn in fornecedores:
            caminho = gerar_excel_pedido(produtos_com_qtd, forn["nome"], pasta)
            gerados.append(str(caminho))

        messagebox.showinfo(
            "Pedidos gerados!",
            f"{len(gerados)} planilha(s) em:\n{pasta}\n\n" + "\n".join(
                __import__("pathlib").Path(g).name for g in gerados
            ),
        )
        if sys.platform == "win32":
            os.startfile(pasta)
        else:
            os.system(f'xdg-open "{pasta}"')
