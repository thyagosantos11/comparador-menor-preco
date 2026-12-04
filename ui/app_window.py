"""Main application window and composition of UI feature mixins."""

import customtkinter as ctk
from constants import AZUL_ESCURO, AZUL_MED, CINZA_BG, CINZA_BORDA, CINZA_CARD, TEXTO_CLARO, TEXTO_ESCURO
from ui.aba_pedido import PedidoMixin
from ui.aba_fornecedores import FornecedoresMixin
from ui.aba_planilhas import PlanilhasMixin
from ui.aba_historico import HistoricoMixin
from ui.aba_comparacao import ComparacaoMixin
from ui.aba_ferramentas import FerramentasMixin
from ui.aba_relatorio import RelatorioMixin


class AppWindow(PedidoMixin, FornecedoresMixin, PlanilhasMixin, HistoricoMixin, ComparacaoMixin, FerramentasMixin, RelatorioMixin, ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Comparador de Menor Preço")
        self.geometry("1260x900")
        self.minsize(1100, 760)
        self.resizable(True, True)
        self.configure(fg_color=CINZA_BG)
        self.arquivo_entrada = None
        self.arquivo_saida   = None
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._fechar_app)
        try:
            self._backup_automatico()
        except Exception as exc:
            if hasattr(self, "_planilha_status"):
                self._planilha_status.configure(text=f"Aviso: não foi possível criar o backup automático: {exc}")

    def _build_ui(self):
        # Header
        header = ctk.CTkFrame(self, fg_color=AZUL_ESCURO, corner_radius=0, height=88)
        header.pack(fill="x")
        header.pack_propagate(False)
        ctk.CTkLabel(
            header, text="Comparador de Preços",
            font=ctk.CTkFont(family="Segoe UI", size=24, weight="bold"),
            text_color="white",
        ).pack(anchor="w", side="left", padx=(26, 12))
        ctk.CTkLabel(header, text="Pedidos e cotações em um só lugar",
            font=ctk.CTkFont(family="Segoe UI", size=12), text_color="#C5D8EA").pack(side="left", pady=(16,0))
        self.lbl_margin_visible = ctk.CTkLabel(header, text="Margem mínima: —",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"), text_color="#D6E7F7")
        self.lbl_margin_visible.pack(side="right", padx=24)

        # Abas
        nav_shell = ctk.CTkFrame(self, fg_color=CINZA_CARD, corner_radius=14,
                                 border_width=1, border_color=CINZA_BORDA)
        nav_shell.pack(fill="both", expand=True, padx=18, pady=(12, 16))
        self.tabview = ctk.CTkTabview(nav_shell, fg_color=CINZA_BG, corner_radius=12,
                                       segmented_button_fg_color="#EAF0F7",
                                       segmented_button_selected_color=AZUL_ESCURO,
                                       segmented_button_selected_hover_color=AZUL_MED,
                                       segmented_button_unselected_color="#EAF0F7",
                                       segmented_button_unselected_hover_color="#DCE8F4",
                                       text_color=TEXTO_ESCURO, text_color_disabled=TEXTO_CLARO)
        self.tabview.pack(fill="both", expand=True, padx=10, pady=(8, 10))
        self.tabview.add("Pedido")
        self.tabview.add("Cotações e resultados")
        self.tabview.add("Planilhas")
        self.tabview.add("Histórico de preços")
        self.tabview.add("Fornecedores")
        self.tabview.add("Ferramentas")
        self.tabview._segmented_button.configure(width=158, height=42,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"), corner_radius=10)

        self._build_aba_pedido(self.tabview.tab("Pedido"))
        self._build_aba_comparacao(self.tabview.tab("Cotações e resultados"))
        self._build_aba_planilhas(self.tabview.tab("Planilhas"))
        self._build_aba_historico(self.tabview.tab("Histórico de preços"))
        self._build_aba_fornecedores(self.tabview.tab("Fornecedores"))
        self._build_aba_ferramentas(self.tabview.tab("Ferramentas"))
        self._update_margin_display()
        self._atualizar_catalogo_completo(abrir_aba=True)

    def _section_header(self, parent, texto):
        ctk.CTkLabel(parent, text=texto.upper(),
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=TEXTO_CLARO).pack(anchor="w", padx=2, pady=(10,4))
