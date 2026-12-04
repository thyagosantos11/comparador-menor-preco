"""Settings, backup, restore, and application shutdown."""

import sqlite3
import os
import sys
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox
import customtkinter as ctk
from constants import AZUL_ESCURO, CINZA_BG, CINZA_BORDA, CINZA_CARD, TEXTO_ESCURO, TEXTO_MEDIO
from database.db import BACKUP_DIR, DB_PATH, backup_sqlite, criar_backup_automatico, db_margem, db_set_margem


class FerramentasMixin:
    def _build_aba_ferramentas(self, parent):
        body = ctk.CTkFrame(parent, fg_color=CINZA_BG)
        body.pack(fill="both", expand=True, padx=22, pady=18)
        ctk.CTkLabel(body, text="Configurações e ferramentas", font=ctk.CTkFont(family="Segoe UI", size=21, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=2, pady=(0,4))
        ctk.CTkLabel(body, text="Ajuste as regras de compra, confira respostas e cuide dos seus backups.", font=ctk.CTkFont(family="Segoe UI", size=12), text_color=TEXTO_MEDIO).pack(anchor="w", padx=2, pady=(0,16))

        grid = ctk.CTkFrame(body, fg_color="transparent")
        grid.pack(fill="x")
        for col in range(2):
            grid.grid_columnconfigure(col, weight=1, uniform="tools")

        margin = ctk.CTkFrame(grid, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        margin.grid(row=0, column=0, sticky="nsew", padx=(0,7), pady=6)
        ctk.CTkLabel(margin, text="Margem mínima", font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=16, pady=(14,3))
        ctk.CTkLabel(margin, text="O alerta de margem usa este limite ao comparar preços de compra com preço de venda.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO, wraplength=460, justify="left").pack(anchor="w", padx=16, pady=(0,7))
        margin_row = ctk.CTkFrame(margin, fg_color="transparent")
        margin_row.pack(fill="x", padx=12, pady=(0,12))
        self.lbl_margin_tool = ctk.CTkLabel(margin_row, text=f"Atual: {db_margem():g}%", font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"), text_color=AZUL_ESCURO)
        self.lbl_margin_tool.pack(side="left", padx=4)
        ctk.CTkButton(margin_row, text="Alterar margem", height=38, command=self._margem_ui).pack(side="right", padx=4)

        backup = ctk.CTkFrame(grid, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        backup.grid(row=0, column=1, sticky="nsew", padx=(7,0), pady=6)
        ctk.CTkLabel(backup, text="Backup do banco", font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=16, pady=(14,3))
        ctk.CTkLabel(backup, text="Exporte uma cópia dos produtos, fornecedores e cotações, ou restaure um backup existente.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO, wraplength=460, justify="left").pack(anchor="w", padx=16, pady=(0,7))
        backup_row = ctk.CTkFrame(backup, fg_color="transparent")
        backup_row.pack(fill="x", padx=12, pady=(0,12))
        ctk.CTkButton(backup_row, text="Exportar backup", height=38, fg_color=AZUL_ESCURO, command=self._backup_db).pack(side="left", expand=True, fill="x", padx=4)
        ctk.CTkButton(backup_row, text="Restaurar backup", height=38, fg_color="#5A7A9A", command=self._restore_db).pack(side="left", expand=True, fill="x", padx=4)
        ctk.CTkButton(backup_row, text="Abrir pasta", height=38, fg_color="#E8EEF5", hover_color="#D8E2EE", text_color=TEXTO_ESCURO, command=self._abrir_pasta_backups).pack(side="left", expand=True, fill="x", padx=4)
        ctk.CTkLabel(backup, text="Cópias automáticas ao abrir e fechar (14 mais recentes): %USERPROFILE%\\comparador_precos_backups", font=ctk.CTkFont(family="Segoe UI", size=10), text_color=TEXTO_MEDIO, wraplength=460, justify="left").pack(anchor="w", padx=16, pady=(0,12))

        pending = ctk.CTkFrame(grid, fg_color=CINZA_CARD, corner_radius=12, border_width=1, border_color=CINZA_BORDA)
        pending.grid(row=1, column=0, columnspan=2, sticky="ew", padx=0, pady=6)
        ctk.CTkLabel(pending, text="Respostas dos fornecedores", font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"), text_color=TEXTO_ESCURO).pack(anchor="w", padx=16, pady=(14,3))
        ctk.CTkLabel(pending, text="Veja quais participantes ainda não têm preço para os produtos selecionados no pedido atual.", font=ctk.CTkFont(family="Segoe UI", size=11), text_color=TEXTO_MEDIO).pack(anchor="w", padx=16, pady=(0,8))
        ctk.CTkButton(pending, text="Ver cotações pendentes", height=40, command=self._mostrar_pendencias).pack(anchor="w", padx=16, pady=(0,14))

    def _backup_db(self):
        dest = filedialog.asksaveasfilename(title="Exportar backup", defaultextension=".db", initialfile="comparador_precos_backup.db", filetypes=[("SQLite", "*.db")])
        if dest:
            try:
                if Path(dest).resolve() == DB_PATH.resolve():
                    raise ValueError("Escolha um arquivo diferente do banco em uso.")
                backup_sqlite(DB_PATH, dest)
                messagebox.showinfo("Backup concluído", f"Backup conferido e salvo em:\n{dest}")
            except Exception as exc:
                messagebox.showerror("Falha no backup", f"Não foi possível exportar o banco.\n\n{exc}")

    def _backup_automatico(self):
        path = criar_backup_automatico()
        if path and hasattr(self, "_planilha_status"):
            self._planilha_status.configure(text=f"Cópia de segurança automática criada · {path.name}")

    def _abrir_pasta_backups(self):
        try:
            BACKUP_DIR.mkdir(parents=True, exist_ok=True)
            if sys.platform == "win32":
                os.startfile(str(BACKUP_DIR))
            else:
                messagebox.showinfo("Pasta de backups", str(BACKUP_DIR), parent=self)
        except Exception as exc:
            messagebox.showerror("Não foi possível abrir a pasta", str(exc), parent=self)

    def _fechar_app(self):
        try:
            self._save_draft()
            self._backup_automatico()
        except Exception as exc:
            if not messagebox.askyesno("Backup não concluído", f"Não foi possível criar a cópia automática:\n{exc}\n\nDeseja fechar mesmo assim?", parent=self):
                return
        self.destroy()

    def _restore_db(self):
        source_path = filedialog.askopenfilename(title="Escolha o backup SQLite para restaurar", filetypes=[("Banco SQLite", "*.db *.sqlite *.sqlite3"), ("Todos os arquivos", "*.*")])
        if not source_path: return
        if Path(source_path).resolve() == DB_PATH.resolve():
            messagebox.showwarning("Arquivo atual", "Escolha um arquivo de backup diferente do banco em uso."); return
        if not messagebox.askyesno("Confirmar restauração", "A restauração substituirá o banco atual. O app criará uma cópia de segurança antes de continuar. Deseja restaurar este backup?"):
            return
        src = None
        try:
            src = sqlite3.connect(source_path)
            tables = {r[0] for r in src.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            if not {"produtos","fornecedores"}.issubset(tables):
                raise ValueError("Esse arquivo não parece ser um backup válido do Comparador de Preços.")
            integrity = src.execute("PRAGMA integrity_check").fetchone()[0]
            if integrity != "ok":
                raise ValueError("O arquivo de backup está danificado e não pode ser restaurado.")
            BACKUP_DIR.mkdir(parents=True, exist_ok=True)
            safety_path = BACKUP_DIR / f"comparador_precos_antes_restauracao_{datetime.now():%Y%m%d_%H%M%S}.db"
            backup_sqlite(DB_PATH, safety_path)
            with sqlite3.connect(DB_PATH) as current:
                src.backup(current)
            messagebox.showinfo("Backup restaurado", f"O banco foi restaurado. Cópia do banco anterior:\n{safety_path}\n\nFeche e reabra o app para carregar os dados restaurados.")
            self.destroy()
        except Exception as e:
            messagebox.showerror("Falha ao restaurar", str(e))
        finally:
            if src is not None:
                src.close()

    def _margem_ui(self):
        valor = ctk.CTkInputDialog(text=f"Nova margem mínima em %. Valor atual: {db_margem():g}%", title="Configurar margem").get_input()
        if valor is not None:
            try:
                db_set_margem(float(valor.replace(",", ".")))
                self._update_margin_display()
                if hasattr(self, "_planilha_canvas") and self._planilha_mode_var.get() == "Catálogo completo":
                    self._draw_planilha_canvas()
            except ValueError: messagebox.showerror("Valor inválido", "Digite uma porcentagem numérica.")

    def _update_margin_display(self):
        if hasattr(self, "lbl_margin_visible"):
            self.lbl_margin_visible.configure(text=f"Margem mínima: {db_margem():g}%")
        if hasattr(self, "lbl_margin_tool"):
            self.lbl_margin_tool.configure(text=f"Atual: {db_margem():g}%")
