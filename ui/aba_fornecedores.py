"""Supplier management, supplier ranking, profiles, and price charts."""

import re
import sqlite3
import io
from tkinter import filedialog, messagebox
import tkinter as tk
from tkinter import ttk
import customtkinter as ctk
try:
    from PIL import Image
except ImportError:
    Image = None
from constants import AZUL_ESCURO, AZUL_MED, CINZA_BG, CINZA_BORDA, CINZA_CARD, TEXTO_CLARO, TEXTO_ESCURO, TEXTO_MEDIO, VERDE
from database.db import db_add_fornecedor, db_fornecedores, db_precos_recentes_produto, db_ranking_fornecedores, db_remove_fornecedor, db_update_fornecedor, get_conn


class FornecedoresMixin:
    def _build_aba_fornecedores(self, parent):
        body = ctk.CTkFrame(parent, fg_color=CINZA_BG)
        body.pack(fill="both", expand=True, padx=22, pady=18)
        intro = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        intro.pack(fill="x", pady=(0,14))
        ctk.CTkLabel(intro, text="Seus fornecedores", font=ctk.CTkFont(family="Segoe UI", size=20, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=18, pady=(14,2))
        ctk.CTkLabel(intro, text="Cadastre cada fornecedor uma vez. O telefone com código do país habilita o envio da cotação pelo WhatsApp.", font=ctk.CTkFont(family="Segoe UI", size=12), text_color=TEXTO_MEDIO).pack(anchor="w", padx=18, pady=(0,14))

        form = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        form.pack(fill="x", pady=(0,14))
        ctk.CTkLabel(form, text="ADICIONAR FORNECEDOR", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color=TEXTO_CLARO).pack(anchor="w", padx=16, pady=(13,7))
        fields = ctk.CTkFrame(form, fg_color="transparent"); fields.pack(fill="x", padx=14, pady=(0,14))
        name_box = ctk.CTkFrame(fields, fg_color="transparent"); name_box.pack(side="left", fill="x", expand=True, padx=(0,10))
        phone_box = ctk.CTkFrame(fields, fg_color="transparent"); phone_box.pack(side="left", fill="x", expand=True, padx=(0,10))
        ctk.CTkLabel(name_box, text="Nome", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO).pack(anchor="w")
        self._entry_forn = ctk.CTkEntry(name_box, placeholder_text="Ex.: Distribuidora Central", height=42, font=ctk.CTkFont(family="Segoe UI", size=13))
        self._entry_forn.pack(fill="x", pady=(3,0)); self._entry_forn.bind("<Return>", lambda e: self._adicionar_fornecedor())
        ctk.CTkLabel(phone_box, text="WhatsApp com código do país (opcional)", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO).pack(anchor="w")
        self._entry_forn_phone = ctk.CTkEntry(phone_box, placeholder_text="Ex.: 5511999999999", height=42, font=ctk.CTkFont(family="Segoe UI", size=13))
        self._entry_forn_phone.pack(fill="x", pady=(3,0))
        ctk.CTkButton(fields, text="＋  Adicionar fornecedor", width=190, height=42, font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), fg_color=AZUL_ESCURO, hover_color=AZUL_MED, command=self._adicionar_fornecedor).pack(side="left", pady=(20,0))

        list_head = ctk.CTkFrame(body, fg_color="transparent"); list_head.pack(fill="x", pady=(0,6))
        ctk.CTkLabel(list_head, text="RANKING DE PREÇOS MENORES", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color=TEXTO_ESCURO).pack(side="left")
        self._forn_refresh_status = ctk.CTkLabel(list_head, text="Mais produtos com menor preço primeiro · desempate pelo preço médio", font=ctk.CTkFont(family="Segoe UI", size=10), text_color=TEXTO_CLARO)
        self._forn_refresh_status.pack(side="right", padx=(8,0))
        ctk.CTkButton(list_head, text="Atualizar fornecedores", width=165, height=34, font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"), fg_color=AZUL_ESCURO, hover_color=AZUL_MED, command=self._atualizar_lista_fornecedores).pack(side="right", padx=(8,0))
        self._forn_tags_frame = ctk.CTkScrollableFrame(body, fg_color="transparent", corner_radius=10)
        self._forn_tags_frame.pack(fill="both", expand=True)
        self._render_forn_tags()

    def _render_forn_tags(self):
        for w in self._forn_tags_frame.winfo_children():
            w.destroy()
        ranking = db_ranking_fornecedores()
        for position, forn in enumerate(ranking, start=1):
            row = ctk.CTkFrame(self._forn_tags_frame, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
            row.pack(fill="x", padx=4, pady=4)
            if forn.get("foto"):
                try:
                    pil = Image.open(io.BytesIO(forn["foto"])).convert("RGB")
                    photo = ctk.CTkImage(light_image=pil, dark_image=pil, size=(58,58))
                    avatar = ctk.CTkLabel(row, text="", image=photo, width=58, height=58)
                    avatar.image = photo
                except Exception:
                    avatar = ctk.CTkLabel(row, text=forn["nome"][:1].upper(), width=58, height=58, corner_radius=12, fg_color="#EAF0F7", text_color=AZUL_ESCURO)
            else:
                avatar = ctk.CTkLabel(row, text=forn["nome"][:1].upper(), width=58, height=58, corner_radius=12, fg_color="#EAF0F7", text_color=AZUL_ESCURO, font=ctk.CTkFont(size=20, weight="bold"))
            avatar.pack(side="left", padx=(12,10), pady=9)
            info = ctk.CTkFrame(row, fg_color="transparent"); info.pack(side="left", fill="x", expand=True, padx=2, pady=8)
            ctk.CTkLabel(info, text=f"#{position}  {forn['nome']}", font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"), text_color=TEXTO_ESCURO, anchor="w").pack(anchor="w")
            phone = re.sub(r"\D", "", forn.get("telefone", ""))
            average = f"R$ {forn['preco_medio']:.2f}".replace(".", ",") if forn["preco_medio"] is not None else "sem preços"
            stats = f"Menor preço em {forn['vitorias']} produto(s)  ·  Preço médio: {average}  ·  {forn['cotacoes']} cotações"
            ctk.CTkLabel(info, text=stats, font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO, anchor="w").pack(anchor="w", pady=(2,0))
            ctk.CTkLabel(info, text=("WhatsApp: +" + phone) if phone else "WhatsApp ainda não cadastrado", font=ctk.CTkFont(family="Segoe UI", size=10), text_color=TEXTO_MEDIO if phone else TEXTO_CLARO, anchor="w").pack(anchor="w", pady=(2,0))
            ctk.CTkButton(row, text="Comparar preços", width=132, height=36, font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"), command=lambda f=forn: self._comparar_precos_fornecedor(f)).pack(side="right", padx=(4,8), pady=10)
            ctk.CTkButton(row, text="Editar", width=72, height=36, font=ctk.CTkFont(family="Segoe UI", size=11), fg_color="#5A7A9A", hover_color=AZUL_ESCURO, command=lambda f=forn: self._editar_fornecedor(f)).pack(side="right", padx=4, pady=10)
            ctk.CTkButton(row, text="Remover", width=76, height=36, font=ctk.CTkFont(family="Segoe UI", size=11), fg_color="#FDECEA", hover_color="#F7D7D2", text_color="#A32D2D", command=lambda f=forn: self._remover_fornecedor(f["id"])).pack(side="right", padx=4, pady=10)
        self._refresh_history_selectors()

    def _atualizar_lista_fornecedores(self):
        self._render_forn_tags()
        if hasattr(self, "_forn_refresh_status"):
            total = len(db_fornecedores())
            self._forn_refresh_status.configure(text=f"Lista atualizada · {total} fornecedor(es)")

    def _editar_fornecedor(self, fornecedor):
        dlg = ctk.CTkToplevel(self); dlg.title("Editar fornecedor"); dlg.geometry("460x480"); dlg.transient(self); dlg.grab_set()
        form = ctk.CTkFrame(dlg, fg_color=CINZA_BG); form.pack(fill="both", expand=True, padx=18, pady=18)
        ctk.CTkLabel(form, text="Editar fornecedor", font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", pady=(0,12))
        ctk.CTkLabel(form, text="Nome").pack(anchor="w")
        name = ctk.CTkEntry(form, height=40, font=ctk.CTkFont(family="Segoe UI", size=13)); name.pack(fill="x", pady=(3,10)); name.insert(0, fornecedor["nome"])
        ctk.CTkLabel(form, text="WhatsApp com código do país").pack(anchor="w")
        phone = ctk.CTkEntry(form, height=40, font=ctk.CTkFont(family="Segoe UI", size=13)); phone.pack(fill="x", pady=(3,14)); phone.insert(0, fornecedor.get("telefone", ""))
        ctk.CTkLabel(form, text="Foto do fornecedor", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold")).pack(anchor="w")
        photo_row = ctk.CTkFrame(form, fg_color="transparent"); photo_row.pack(fill="x", pady=(5,12))
        photo_data = {"value": fornecedor.get("foto")}
        preview = ctk.CTkLabel(photo_row, text="Sem foto", width=76, height=76, corner_radius=10, fg_color="#EAF0F7", text_color=TEXTO_MEDIO)
        preview.pack(side="left", padx=(0,10))
        def show_preview():
            if not photo_data["value"]:
                preview.configure(image=None, text="Sem foto")
                preview.image = None
                return
            if Image is None:
                preview.configure(image=None, text="Instale Pillow")
                preview.image = None
                return
            try:
                pil = Image.open(io.BytesIO(photo_data["value"])).convert("RGB")
                img = ctk.CTkImage(light_image=pil, dark_image=pil, size=(76,76))
                preview.configure(image=img, text="")
                preview.image = img
            except Exception:
                preview.configure(image=None, text="Foto inválida")
        def choose_photo():
            if Image is None:
                messagebox.showerror("Componente necessário", "Para escolher e exibir fotos, instale Pillow com:\n\npython -m pip install pillow", parent=dlg)
                return
            path = filedialog.askopenfilename(title="Escolha a foto do fornecedor", filetypes=[("Imagens", "*.png *.jpg *.jpeg *.bmp *.webp")])
            if not path: return
            try:
                pil = Image.open(path).convert("RGB")
                pil.thumbnail((512,512))
                data = io.BytesIO(); pil.save(data, format="PNG", optimize=True)
                photo_data["value"] = data.getvalue()
                show_preview()
            except Exception as e:
                messagebox.showerror("Foto inválida", f"Não foi possível abrir a imagem.\n{e}", parent=dlg)
        photo_actions = ctk.CTkFrame(photo_row, fg_color="transparent"); photo_actions.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(photo_actions, text="Escolher foto…", height=34, command=choose_photo).pack(fill="x", pady=(0,6))
        ctk.CTkButton(photo_actions, text="Remover foto", height=30, fg_color="transparent", text_color="#A32D2D", command=lambda: (photo_data.update(value=None), show_preview())).pack(fill="x")
        show_preview()
        def save():
            if not name.get().strip(): messagebox.showwarning("Nome obrigatório", "Informe o nome do fornecedor.", parent=dlg); return
            try:
                db_update_fornecedor(fornecedor["id"], name.get(), phone.get(), photo_data["value"]); dlg.destroy(); self._render_forn_tags(); self._atualizar_catalogo_completo()
            except sqlite3.IntegrityError:
                messagebox.showerror("Fornecedor duplicado", "Já existe um fornecedor com esse nome.", parent=dlg)
        ctk.CTkButton(form, text="Salvar alterações", height=42, font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), fg_color=AZUL_ESCURO, command=save).pack(fill="x")

    def _comparar_precos_fornecedor(self, fornecedor):
        with get_conn() as conn:
            products = [r[0] for r in conn.execute("SELECT DISTINCT p.nome FROM produtos p JOIN cotacoes c ON c.produto_id=p.id ORDER BY p.nome COLLATE NOCASE")]
        if not products:
            messagebox.showinfo("Sem histórico de preços", "Ainda não há cotações importadas para comparar.")
            return
        dlg = ctk.CTkToplevel(self); dlg.title(f"Preços de {fornecedor['nome']}"); dlg.geometry("850x620"); dlg.minsize(640,480); dlg.transient(self)
        body = ctk.CTkFrame(dlg, fg_color=CINZA_BG); body.pack(fill="both", expand=True, padx=18, pady=16)
        ctk.CTkLabel(body, text=f"Comparar {fornecedor['nome']} com o mercado", font=ctk.CTkFont(family="Segoe UI", size=19, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w")
        ctk.CTkLabel(body, text="Escolha um produto para comparar as cotações mais recentes de todos os fornecedores.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO).pack(anchor="w", pady=(3,10))
        filter_row = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=9); filter_row.pack(fill="x", pady=(0,10))
        ctk.CTkLabel(filter_row, text="Produto", text_color=TEXTO_MEDIO).pack(side="left", padx=(10,6), pady=9)
        product_var = tk.StringVar(value=products[0])
        menu = ctk.CTkOptionMenu(filter_row, variable=product_var, values=products, command=lambda _: draw())
        menu.pack(side="left", fill="x", expand=True, padx=(0,10), pady=7)
        graph_frame = ctk.CTkFrame(body, fg_color=CINZA_CARD, corner_radius=10, border_width=1, border_color=CINZA_BORDA)
        graph_frame.pack(fill="both", expand=True)
        canvas = tk.Canvas(graph_frame, bg="#FFFFFF", highlightthickness=0)
        scrollbar = ttk.Scrollbar(graph_frame, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True, padx=(7,0), pady=7); scrollbar.pack(side="right", fill="y", padx=(0,6), pady=7)
        def draw(event=None):
            canvas.delete("all")
            offers = db_precos_recentes_produto(product_var.get())
            width = max(canvas.winfo_width(), 500); height = max(canvas.winfo_height(), 320)
            if not offers:
                canvas.create_text(width/2,height/2,text="Não há preços recentes para este produto.",fill=TEXTO_MEDIO,font=("Segoe UI",12)); return
            ordered = sorted(offers.items(), key=lambda pair:(pair[1],pair[0].casefold()))
            max_price = max(price for _,price in ordered) or 1
            left = min(max(max(len(name) for name,_ in ordered)*8+30,170),width//2)
            bar_width = max(width-left-120,100); row_height = 46; top = 20
            for index,(supplier_name,price) in enumerate(ordered):
                y = top + index*row_height; is_best = abs(price-ordered[0][1]) < .000001; is_selected = supplier_name == fornecedor["nome"]
                color = VERDE if is_best else (AZUL_MED if is_selected else "#9DB4CA")
                canvas.create_text(left-12,y+13,text=supplier_name,anchor="e",fill=TEXTO_ESCURO,font=("Segoe UI",10,"bold" if is_selected else "normal"))
                canvas.create_rectangle(left,y,left+bar_width,y+27,fill="#EEF3F8",outline="")
                length = max(3,bar_width*(price/max_price))
                canvas.create_rectangle(left,y,left+length,y+27,fill=color,outline="")
                label_x=min(left+length+8,width-85)
                canvas.create_text(label_x,y+13,text=f"R$ {price:.2f}".replace(".",","),anchor="w",fill=TEXTO_ESCURO,font=("Segoe UI",10,"bold"))
                if is_best: canvas.create_text(width-14,y+13,text="MENOR",anchor="e",fill=VERDE,font=("Segoe UI",9,"bold"))
            total_height=top+len(ordered)*row_height+10
            canvas.configure(scrollregion=(0,0,width,total_height))
        canvas.bind("<Configure>", draw)
        draw()

    def _adicionar_fornecedor(self):
        nome = self._entry_forn.get().strip()
        telefone = self._entry_forn_phone.get().strip()
        if not nome:
            messagebox.showwarning("Nome obrigatório", "Digite o nome do fornecedor."); return
        try:
            db_add_fornecedor(nome, telefone)
        except sqlite3.IntegrityError:
            messagebox.showwarning("Fornecedor já cadastrado", "Esse fornecedor já está na lista."); return
        self._entry_forn.delete(0, "end")
        self._entry_forn_phone.delete(0, "end")
        self._render_forn_tags()
        self._atualizar_catalogo_completo()

    def _remover_fornecedor(self, fid):
        forn = next((f for f in db_fornecedores() if f["id"] == fid), None)
        if not forn or not messagebox.askyesno("Remover fornecedor", f"Remover {forn['nome']} da lista?"):
            return
        db_remove_fornecedor(fid)
        self._render_forn_tags()
        self._atualizar_catalogo_completo()
