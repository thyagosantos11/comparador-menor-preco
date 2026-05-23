import customtkinter as ctk

from constants import (
    AZUL_ESCURO, AZUL_MED, CINZA_BG, CINZA_CARD,
    CINZA_BORDA, TEXTO_ESCURO, TEXTO_CLARO,
)
from database.db import init_db
from ui.aba_pedido import AbaPedido
from ui.aba_comparacao import AbaComparacao


class AppWindow(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Comparador de Menor Preço")
        self.geometry("720x760")
        self.resizable(False, False)
        self.configure(fg_color=CINZA_BG)

        init_db()
        self._build_ui()

    def _build_ui(self) -> None:
        self._build_header()
        self._build_tabs()

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color=AZUL_ESCURO, corner_radius=0, height=70)
        header.pack(fill="x")
        header.pack_propagate(False)

        ctk.CTkLabel(
            header,
            text="  📊  Comparador de Menor Preço",
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
            text_color="white",
        ).pack(side="left", padx=24)

        ctk.CTkLabel(
            header,
            text="Mercadinho Esperança",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="#A8C8E8",
        ).pack(side="right", padx=24)

    def _build_tabs(self) -> None:
        self.tabview = ctk.CTkTabview(
            self,
            fg_color=CINZA_BG,
            segmented_button_fg_color=CINZA_CARD,
            segmented_button_selected_color=AZUL_ESCURO,
            segmented_button_selected_hover_color=AZUL_MED,
            segmented_button_unselected_color=CINZA_CARD,
            segmented_button_unselected_hover_color="#E0E8F5",
            text_color=TEXTO_ESCURO,
            text_color_disabled=TEXTO_CLARO,
        )
        self.tabview.pack(fill="both", expand=True, padx=16, pady=(12, 16))
        self.tabview.add("📋  Montar Pedido")
        self.tabview.add("📊  Comparar Preços")

        AbaPedido(self.tabview.tab("📋  Montar Pedido"))
        AbaComparacao(self.tabview.tab("📊  Comparar Preços"))
