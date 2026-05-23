import os
import sys
import threading
from pathlib import Path
from tkinter import filedialog

import customtkinter as ctk

from constants import (
    AZUL_ESCURO, AZUL_MED, CINZA_BG, CINZA_CARD,
    CINZA_BORDA, TEXTO_CLARO, TEXTO_ESCURO, TEXTO_MEDIO, VERDE,
)
from core.comparador import calcular_menor, carregar_planilha
from core.exportador import gerar_excel_comparacao


class AbaComparacao(ctk.CTkFrame):
    def __init__(self, parent):
        super().__init__(parent, fg_color=CINZA_BG)
        self.pack(fill="both", expand=True, padx=8, pady=8)

        self.arquivo_entrada: str | None = None
        self.arquivo_saida:   str | None = None

        self._build_card_entrada()
        self._build_card_saida()
        self._build_botao_processar()
        self._build_progress()
        self._build_log()
        self._build_botao_abrir()

    # ── Widgets ───────────────────────────────────────────────────────────────

    def _build_card_entrada(self) -> None:
        card = ctk.CTkFrame(self, fg_color=CINZA_CARD, corner_radius=10,
                            border_width=1, border_color=CINZA_BORDA)
        card.pack(fill="x", pady=(0, 12))
        inner = ctk.CTkFrame(card, fg_color="transparent")
        inner.pack(fill="x", padx=16, pady=14)

        ctk.CTkLabel(inner, text="1. Selecione a planilha de entrada",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=TEXTO_ESCURO).pack(anchor="w")
        ctk.CTkLabel(inner, text="Arquivo RELAÇÃO DE COMPRA.xlsx",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=TEXTO_CLARO).pack(anchor="w", pady=(1, 10))

        row = ctk.CTkFrame(inner, fg_color="transparent")
        row.pack(fill="x")
        self.lbl_entrada = ctk.CTkLabel(row, text="Nenhum arquivo selecionado",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXTO_CLARO, fg_color="#F0F4F9", corner_radius=6, anchor="w")
        self.lbl_entrada.pack(side="left", fill="x", expand=True, ipady=8, ipadx=10)
        ctk.CTkButton(row, text="Procurar...",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            width=100, height=36, fg_color=AZUL_ESCURO, hover_color=AZUL_MED,
            corner_radius=6, command=self._selecionar_entrada).pack(side="left", padx=(8, 0))

    def _build_card_saida(self) -> None:
        card = ctk.CTkFrame(self, fg_color=CINZA_CARD, corner_radius=10,
                            border_width=1, border_color=CINZA_BORDA)
        card.pack(fill="x", pady=(0, 12))
        inner = ctk.CTkFrame(card, fg_color="transparent")
        inner.pack(fill="x", padx=16, pady=14)

        ctk.CTkLabel(inner, text="2. Escolha onde salvar o resultado",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=TEXTO_ESCURO).pack(anchor="w")
        ctk.CTkLabel(inner, text="O arquivo resultado_menor_preco.xlsx será salvo aqui",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=TEXTO_CLARO).pack(anchor="w", pady=(1, 10))

        row = ctk.CTkFrame(inner, fg_color="transparent")
        row.pack(fill="x")
        self.lbl_saida = ctk.CTkLabel(row, text="Mesma pasta do arquivo de entrada",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXTO_CLARO, fg_color="#F0F4F9", corner_radius=6, anchor="w")
        self.lbl_saida.pack(side="left", fill="x", expand=True, ipady=8, ipadx=10)
        ctk.CTkButton(row, text="Escolher...",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            width=100, height=36, fg_color="#5A7A9A", hover_color="#4A6A8A",
            corner_radius=6, command=self._selecionar_saida).pack(side="left", padx=(8, 0))

    def _build_botao_processar(self) -> None:
        self.btn_processar = ctk.CTkButton(
            self, text="⚡  Gerar Relatório Comparativo",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            height=50, fg_color=AZUL_ESCURO, hover_color=AZUL_MED,
            corner_radius=10, command=self._iniciar_processamento, state="disabled")
        self.btn_processar.pack(fill="x", pady=(4, 0))

    def _build_progress(self) -> None:
        self.progress = ctk.CTkProgressBar(
            self, height=6, fg_color="#D0DAE8", progress_color=VERDE)
        self.progress.pack(fill="x", pady=(12, 0))
        self.progress.set(0)

    def _build_log(self) -> None:
        log_frame = ctk.CTkFrame(self, fg_color=CINZA_CARD, corner_radius=10,
                                 border_width=1, border_color=CINZA_BORDA)
        log_frame.pack(fill="both", expand=True, pady=(12, 0))
        ctk.CTkLabel(log_frame, text="Log de execução",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=TEXTO_CLARO).pack(anchor="w", padx=14, pady=(10, 0))
        self.log_box = ctk.CTkTextbox(log_frame,
            font=ctk.CTkFont(family="Consolas", size=12),
            fg_color=CINZA_CARD, text_color=TEXTO_MEDIO,
            border_width=0, activate_scrollbars=True, state="disabled")
        self.log_box.pack(fill="both", expand=True, padx=8, pady=(4, 10))

    def _build_botao_abrir(self) -> None:
        self.btn_abrir = ctk.CTkButton(
            self, text="📂  Abrir arquivo gerado",
            font=ctk.CTkFont(family="Segoe UI", size=13),
            height=42, fg_color=VERDE, hover_color="#0F6E56",
            corner_radius=10, command=self._abrir_resultado, state="disabled")
        self.btn_abrir.pack(fill="x", pady=(10, 0))

    # ── Ações ─────────────────────────────────────────────────────────────────

    def _selecionar_entrada(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecionar planilha de entrada",
            filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")])
        if not path:
            return
        self.arquivo_entrada = path
        self.lbl_entrada.configure(text=f"✓  {Path(path).name}", text_color=VERDE)
        self.arquivo_saida = str(Path(path).parent / "resultado_menor_preco.xlsx")
        self.lbl_saida.configure(text=f"  {Path(path).parent}", text_color=TEXTO_MEDIO)
        self.btn_processar.configure(state="normal")
        self.btn_abrir.configure(state="disabled")
        self.progress.set(0)
        self._log_clear()

    def _selecionar_saida(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Salvar resultado como", defaultextension=".xlsx",
            initialfile="resultado_menor_preco.xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        self.arquivo_saida = path
        self.lbl_saida.configure(text=f"  {Path(path).parent}", text_color=TEXTO_MEDIO)

    def _iniciar_processamento(self) -> None:
        if not self.arquivo_entrada or not self.arquivo_saida:
            return
        self.btn_processar.configure(state="disabled", text="Processando...")
        self.btn_abrir.configure(state="disabled")
        self.progress.set(0)
        self._log_clear()
        threading.Thread(target=self._processar, daemon=True).start()

    def _processar(self) -> None:
        try:
            self._log("📂 Lendo planilha...")
            self.progress.set(0.15)
            df, fornecedores = carregar_planilha(self.arquivo_entrada)
            self._log(f"✓  {len(df)} produtos carregados")
            self._log(f"   Fornecedores: {', '.join(f.capitalize() for f in fornecedores)}")
            self.progress.set(0.40)

            self._log("\n⚙️  Calculando menores preços...")
            df = calcular_menor(df, fornecedores)
            sem_cot    = int(df["melhor_forn"].eq("—").sum())
            com_cot    = len(df) - sem_cot
            lucro_baixo = int((df["lucro_pct"] < 20).sum()) if "lucro_pct" in df.columns else 0
            self._log(f"✓  {com_cot} produtos com cotação  |  {sem_cot} sem cotação")
            if lucro_baixo:
                self._log(f"⚠️  {lucro_baixo} produto(s) com margem abaixo de 20%")
            self.progress.set(0.65)

            self._log("\n💾 Gerando Excel formatado...")
            gerar_excel_comparacao(df, fornecedores, self.arquivo_saida)
            self.progress.set(0.95)

            self._log("\n🏆 Ranking de fornecedores:")
            contagem = df[df["melhor_forn"] != "—"]["melhor_forn"].value_counts()
            for forn, qtd in contagem.items():
                bar = "█" * min(int(qtd / max(contagem) * 20), 20)
                self._log(f"   {forn.capitalize():<14} {bar} {qtd} itens")

            self.progress.set(1.0)
            self._log(f"\n✅ Arquivo salvo em:\n   {self.arquivo_saida}")
            self.after(0, lambda: self.btn_abrir.configure(state="normal"))

        except Exception as e:
            self._log(f"\n❌ Erro: {e}")
            self.progress.set(0)
        finally:
            self.after(0, lambda: self.btn_processar.configure(
                state="normal", text="⚡  Gerar Relatório Comparativo"))

    def _abrir_resultado(self) -> None:
        if self.arquivo_saida and os.path.exists(self.arquivo_saida):
            if sys.platform == "win32":
                os.startfile(self.arquivo_saida)
            else:
                os.system(f'xdg-open "{self.arquivo_saida}"')

    def _log(self, msg: str) -> None:
        def _do():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _do)

    def _log_clear(self) -> None:
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")
